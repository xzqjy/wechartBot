# -*- coding: utf-8 -*-
"""小漓 · 机票订票适配服务（v0.4，按会话状态 + 创单/模拟支付页/出票/查单）。

模型只访问本服务；上游真实接口地址、Bearer token、offerToken 都留在本服务内。
v0.3 解决多轮工具调用时“模型记不住隐藏 ID”的问题：
- 查价、翻页、时段筛选、换航班、选航班、选舱位、确认，全部由服务端按 chat_ref
  记住最新状态；模型跨轮不需要传 search_id/flight_id/cabin_id/confirm_token；
- “看更多”自动沿用当前时段和当前页，查价快照过期时会按原条件自动重查；
- “换航班”回当前时段的第 1 页；“选 N”按当前页显示的序号解析航班；
- “选 N”舱位后服务端记住所选舱位，下一轮只需提供乘机人信息；
- 确认时使用当前会话最新待确认订单并重新向上游验价，价格变化要求用户再次确认；
- 验价通过后创单（stub）并生成局域网模拟支付页二维码；手机页确认后自动等待、
  出票（stub）、查单（stub）。第一版不向航司真正下单/锁座/扣款。

endpoints:
  GET  /health
  POST /v1/quotes             新查价（from_city/to_city/date）
  POST /v1/quotes/next        “看更多”：下一批（沿用当前时段/页码）
  POST /v1/quotes/filter      “看上午/下午/晚上/全天”：切换时段，回第 1 页
  POST /v1/quotes/back        “换航班”：回当前时段第 1 页
  POST /v1/flights/detail     “选 N”：按当前页序号返回该航班全部舱位/产品
  POST /v1/orders/select_cabin “选舱位 N”：记住所选舱位
  POST /v1/orders/prepare     提供乘机人信息 → 待确认订单
  POST /v1/orders/confirm     用户确认后重新验价 → 创单 → 返回模拟支付二维码
  POST /v1/orders/confirm_payment 用户回复“已支付”（页面打不开时的兜底）→ 出票/查单
  POST /v1/orders/await_payment 长轮询模拟支付页确认；确认后自动出票/查单
  POST /v1/orders/status      查单：返回当前会话最新订单的支付/出票状态
  GET  /v1/orders/<id>        内部查询（脱敏）
  模拟支付页（lan）           http://<本机局域网IP>:8791/pay/<payment_ref>

第一版创单/查单仍是 stub，真实接口到位后替换 _upstream_create_order /
_upstream_query_order；支付是局域网模拟支付页，真实支付接口到位后替换二维码
生成和页面确认；出票也是 stub，接口到位后替换 _upstream_issue_ticket。
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import logging
import os
import html
import re
import secrets
import socket
import sqlite3
import threading
import time
import traceback
import uuid
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from logging.handlers import RotatingFileHandler
from urllib.parse import parse_qs, urlparse

import requests

try:
    import win32crypt
except Exception:  # pragma: no cover
    win32crypt = None


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
CITIES_PATH = os.path.join(BASE_DIR, "cities.json")
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "orders.sqlite3")
LOG_PATH = os.path.join(BASE_DIR, "adapter.log")


logger = logging.getLogger("ticket_adapter")
logger.setLevel(logging.INFO)
logger.propagate = False
_fh = RotatingFileHandler(LOG_PATH, maxBytes=2 * 1024 * 1024,
                          backupCount=3, encoding="utf-8")
_fh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
logger.addHandler(_fh)
_sh = logging.StreamHandler()
_sh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
logger.addHandler(_sh)


class AdapterError(Exception):
    """业务错误：可安全回给模型/用户，不包含上游 token。"""

    def __init__(self, message: str, code: str = "BAD_REQUEST"):
        super().__init__(message)
        self.message = message
        self.code = code


def _load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return default
    except Exception as e:
        logger.error("读取 %s 失败: %s", path, e)
        return default


def _decrypt_secret(stored):
    if not stored:
        return ""
    s = str(stored)
    if not s.startswith("dpapi:"):
        return s
    if win32crypt is None:
        return ""
    try:
        blob = base64.b64decode(s[len("dpapi:"):])
        return win32crypt.CryptUnprotectData(
            blob, None, None, None, 0)[1].decode("utf-8")
    except Exception as e:
        logger.warning("DPAPI 解密失败: %s", e)
        return ""


def _encrypt_secret(plain):
    if not plain:
        return ""
    if win32crypt is None:
        raise RuntimeError("DPAPI 不可用，拒绝保存敏感信息")
    blob = win32crypt.CryptProtectData(
        str(plain).encode("utf-8"), "xiaoli-ticket-adapter",
        None, None, None, 0)
    return "dpapi:" + base64.b64encode(blob).decode("ascii")


_CFG = _load_json(CONFIG_PATH, {})
_CITY_CFG = _load_json(CITIES_PATH, {})
_CITY_NAMES = _CITY_CFG.get("city_names") or {}
_AIRPORTS = _CITY_CFG.get("airports") or {}

# 机场三字码 → 中文机场名（取 cities.json 里每个码第一次出现的完整叫法）
_AIRPORT_NAMES = {}
for _name, _code in _AIRPORTS.items():
    _AIRPORT_NAMES.setdefault(str(_code).upper(), _name)

# 三字码 → 城市名（中文城市名优先；cities.json 里中文在前）
_CITY_CODE_NAMES = {}
for _name, _ent in _CITY_NAMES.items():
    if not isinstance(_ent, dict):
        continue
    for _k in ("dep", "arr"):
        _code = str(_ent.get(_k) or "").upper()
        if _code:
            _CITY_CODE_NAMES.setdefault(_code, _name)

HOST = str(_CFG.get("host") or "127.0.0.1")
PORT = int(_CFG.get("port") or 8790)
UPSTREAM_BASE = str(_CFG.get("upstream_base") or "").rstrip("/")
QUOTE_PATH = str(_CFG.get("quote_path")
                 or "/openapi/v1/aggregation/quote/search")
VERIFY_PATH = str(_CFG.get("verify_path")
                  or "/openapi/v1/aggregation/quote/verify")
CREATE_PATH = str(_CFG.get("create_path")
                  or "/openapi/v1/aggregation/order/create")
PAY_PATH = str(_CFG.get("pay_path")
               or "/openapi/v1/aggregation/order/pay")
ISSUE_PATH = str(_CFG.get("issue_path")
                 or "/openapi/v1/aggregation/order/issue")
QUERY_PATH = str(_CFG.get("query_path")
                 or "/openapi/v1/aggregation/order/query")
CHANNELS_PATH = str(_CFG.get("channels_path")
                    or "/openapi/v1/aggregation/channels")
SEARCH_CHANNEL_CODE = str(_CFG.get("search_channel_code") or "").strip()
UPSTREAM_TOKEN = _decrypt_secret(
    _CFG.get("upstream_token_enc") or _CFG.get("upstream_token") or "")
BOT_TOKEN = _decrypt_secret(
    _CFG.get("bot_token_enc") or _CFG.get("bot_token") or "")
ORDER_MODE = str(_CFG.get("order_mode") or "stub").strip().lower()
SEARCH_TTL = float(_CFG.get("search_ttl_seconds") or 900)
SEARCH_PRICE_TTL = SEARCH_TTL
SEARCH_CONTEXT_TTL = float(_CFG.get("search_context_ttl_seconds") or 172800)
DETAIL_TTL = float(_CFG.get("detail_ttl_seconds") or 3600)
CONFIRM_TTL = float(_CFG.get("confirm_ttl_seconds") or 600)
PAYMENT_TTL = float(_CFG.get("payment_ttl_seconds") or 1800)
MEDIA_DIR = str(_CFG.get("media_dir") or "").strip()
PAYMENT_MODE = str(_CFG.get("payment_mode") or "mock").strip().lower()
PAYMENT_PAGE_BASE = str(_CFG.get("payment_page_base_url") or "").strip().rstrip("/")
PAYMENT_PAGE_PORT = int(_CFG.get("payment_page_port") or 8791)
PAYMENT_WAIT_SECONDS = float(_CFG.get("payment_wait_seconds") or 90)
REAL_ISSUE_WAIT_SECONDS = float(_CFG.get("real_issue_wait_seconds") or 60)
PAGE_SIZE = max(1, min(10, int(_CFG.get("page_size") or 5)))
MAX_CABINS_PER_FLIGHT = max(1, min(20, int(_CFG.get("max_cabins_per_flight") or 8)))
MAX_SEARCH_SESSIONS = 50
UPSTREAM_TIMEOUT = float(_CFG.get("upstream_timeout_s") or 30.0)
PRICE_EPS = 0.005

_SEARCH_LOCK = threading.Lock()
_SEARCHES: dict[str, dict] = {}
_DB_LOCK = threading.Lock()

_CABIN_FAMILY = {
    "Y": "经济舱",
    "W": "超级经济舱",
}


# ----------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------

def _now():
    return time.time()


def _as_bool(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v)
    return str(v or "").strip().lower() in ("1", "true", "yes", "y", "是")


def _req_str(body, key, label, max_len=200):
    v = body.get(key) if isinstance(body, dict) else None
    if v is None or isinstance(v, (dict, list)):
        raise AdapterError(f"缺少{label}", "BAD_REQUEST")
    s = str(v).strip()
    if not s:
        raise AdapterError(f"缺少{label}", "BAD_REQUEST")
    if len(s) > max_len:
        raise AdapterError(f"{label}过长", "BAD_REQUEST")
    return s


def _to_float(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _fmt_dt(value):
    s = str(value or "").strip()
    if len(s) >= 16 and s[10] in (" ", "T"):
        return s[:16].replace("T", " ")
    return s


def _parse_date(value):
    s = str(value or "").strip().replace("/", "-")
    if re.fullmatch(r"\d{8}", s):
        s = f"{s[:4]}-{s[4:6]}-{s[6:]}"
    try:
        d = datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        raise AdapterError("日期格式不正确，请使用 YYYY-MM-DD，例如 2026-12-29",
                           "BAD_DATE")
    today = date.today()
    if d < today:
        raise AdapterError("出发日期不能早于今天", "BAD_DATE")
    if d > today + timedelta(days=365):
        raise AdapterError("目前只支持查询一年内的航班", "BAD_DATE")
    return d.isoformat()


def _date_label(date_s):
    try:
        d = datetime.strptime(date_s, "%Y-%m-%d").date()
    except Exception:
        return str(date_s or "")
    wd = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
    return f"{d.month}月{d.day}日 {wd[d.weekday()]}"


def _resolve_city(value, direction):
    raw = str(value or "").strip()
    if not raw:
        raise AdapterError("缺少城市", "BAD_CITY")
    compact = re.sub(r"\s+", "", raw)
    upper = compact.upper()
    if re.fullmatch(r"[A-Z]{3}", upper):
        return upper, raw
    key = compact
    if key.endswith("机场"):
        key = key[:-2]
    for k in (key, key.upper()):
        if k in _AIRPORTS:
            return str(_AIRPORTS[k]).upper(), raw
    candidates = [key]
    if key.endswith("市"):
        candidates.append(key[:-1])
    for k in list(candidates):
        candidates.append(k.upper())
    for k in candidates:
        entry = _CITY_NAMES.get(k)
        if isinstance(entry, dict):
            code = entry.get(direction) or entry.get("code")
            if code:
                return str(code).upper(), raw
    raise AdapterError(
        f"未识别的城市「{raw}」。请使用城市全称（如 上海、北京）或机场三字码（如 SHA、PEK）。",
        "UNKNOWN_CITY")


def _city_display_name(raw, code):
    if code in _CITY_CODE_NAMES:
        return _CITY_CODE_NAMES[code]
    an = _AIRPORT_NAMES.get(code)
    if an:
        for city in _CITY_NAMES:
            if city and not city.isascii() and an.startswith(city):
                return city
        return an
    return str(raw or code or "")


def _normalize_slot(value):
    s = str(value or "").strip().lower()
    if s in ("", "全天", "all", "any", "不限", "全部"):
        return "全天", None
    if s in ("上午", "早上", "morning"):
        return "上午", (6 * 60, 12 * 60)
    if s in ("下午", "afternoon"):
        return "下午", (12 * 60, 18 * 60)
    if s in ("晚上", "evening", "night", "傍晚"):
        return "晚上", (18 * 60, 24 * 60)
    if s in ("凌晨", "红眼", "early"):
        return "凌晨", (0, 6 * 60)
    raise AdapterError("时段只支持：全天、上午、下午、晚上、凌晨", "BAD_TIME_SLOT")


def _in_slot(dep_time, window):
    if not window:
        return True
    try:
        dt = datetime.strptime(str(dep_time or ""), "%Y-%m-%d %H:%M")
    except ValueError:
        return False
    m = dt.hour * 60 + dt.minute
    return window[0] <= m < window[1]


def _mask_id(s):
    s = str(s or "")
    if len(s) <= 7:
        return "*" * len(s)
    return s[:3] + "*" * (len(s) - 7) + s[-4:]


def _mask_phone(s):
    s = str(s or "")
    if len(s) < 7:
        return "****"
    return s[:3] + "****" + s[-4:]


def _normalize_id_type(value):
    s = str(value or "ID").strip()
    if s.upper() in ("ID", "ID_CARD", "IDCARD", "身份证", "居民身份证"):
        return "ID"
    raise AdapterError("第一版仅支持使用身份证订票", "ID_TYPE_UNSUPPORTED")


def _normalize_id_number(value):
    s = re.sub(r"\s+", "", str(value or "")).upper()
    if not (re.fullmatch(r"\d{17}[\dX]", s) or re.fullmatch(r"\d{15}", s)):
        raise AdapterError("身份证号格式不正确（应为18位或15位）", "BAD_ID")
    return s


def _normalize_phone(value):
    s = re.sub(r"[\s\-]+", "", str(value or ""))
    if not re.fullmatch(r"1[3-9]\d{9}", s):
        raise AdapterError("手机号格式不正确（应为11位大陆手机号）", "BAD_PHONE")
    return s


def _cabin_label(base, adult):
    """基础舱位 + 销售舱位 → 中文舱位名。

    Y 经济舱 / W 超级经济舱 / 基础 J、C、D 通常为公务舱；但销售舱 A/F
    的 J 舱产品（例如参考图里的“头等舱 A · 管家自营”）按头等舱显示。
    基础 Y 下的 A 舱不误标头等舱。
    """
    base = str(base or "").strip().upper()
    adult = str(adult or "").strip().upper()
    if base in ("Y",):
        return "经济舱"
    if base in ("W",):
        return "超级经济舱"
    if base in ("J", "C", "D"):
        if adult in ("F", "A"):
            return "头等舱"
        return "公务舱"
    if base in ("F", "A"):
        return "头等舱"
    if adult in ("F", "A"):
        return "头等舱"
    if adult in ("C", "D", "J"):
        return "公务舱"
    return "经济舱"


def _stops_label(stops, segments_count):
    if segments_count > 1:
        return "中转"
    if stops and stops > 0:
        return f"经停{stops}次"
    return "直飞"


def _normalize_policy(policy):
    """上游 policy → (归一化报价, 航班去重键, 舱位/产品去重键)。"""
    if not isinstance(policy, dict):
        return None
    segs = [s for s in (policy.get("segments") or []) if isinstance(s, dict)]
    if not segs:
        return None
    segs.sort(key=lambda s: int(s.get("routeNo") or 0))

    remaining = policy.get("remainingSeats")
    if remaining is not None:
        try:
            if int(remaining) <= 0:
                return None
        except (TypeError, ValueError):
            pass

    price = _to_float(policy.get("totalPrice"))
    if price is None:
        price = _to_float(policy.get("adultSettlementPrice"))
    if price is None:
        price = _to_float(policy.get("adultTicketPrice"))
    if price is None:
        return None

    first, last = segs[0], segs[-1]
    flight_nos = [str(s.get("flightNo") or "").strip()
                  for s in segs if s.get("flightNo")]
    dep_time = _fmt_dt(first.get("depTime"))
    arr_time = _fmt_dt(last.get("arrTime"))
    stops = max(len(segs) - 1,
                sum(int(s.get("stopCount") or 0) for s in segs))
    segments_count = len(segs)
    via = [str(s.get("arrAirport") or "").strip()
           for s in segs[:-1] if s.get("arrAirport")]
    booking_class = str(policy.get("adultCabin") or "").strip().upper()
    base_cabin = str(first.get("baseCabin")
                     or policy.get("baseCabin")
                     or booking_class or "").strip().upper()
    cabin_class = _cabin_label(base_cabin, booking_class)

    dep_airport = str(first.get("depAirport") or "").strip().upper()
    arr_airport = str(last.get("arrAirport") or "").strip().upper()
    norm = {
        "flight_no": "/".join(flight_nos),
        "carrier": str(first.get("mainCarrier")
                       or first.get("carrier") or "").strip(),
        "dep_airport": dep_airport,
        "dep_airport_name": _AIRPORT_NAMES.get(dep_airport, dep_airport),
        "arr_airport": arr_airport,
        "arr_airport_name": _AIRPORT_NAMES.get(arr_airport, arr_airport),
        "dep_terminal": str(first.get("depTerminal") or "").strip(),
        "arr_terminal": str(last.get("arrTerminal") or "").strip(),
        "dep_time": dep_time,
        "arr_time": arr_time,
        "dep_hhmm": dep_time[11:16] if len(dep_time) >= 16 else dep_time,
        "arr_hhmm": arr_time[11:16] if len(arr_time) >= 16 else arr_time,
        "stops": stops,
        "segments_count": segments_count,
        "stops_label": _stops_label(stops, segments_count),
        "via": "/".join(via),
        "cabin_class": cabin_class,
        "booking_class": booking_class,
        "base_cabin": base_cabin,
        "remaining_seats": int(remaining) if remaining is not None else None,
        "price": round(price, 2),
        "currency": str(policy.get("currency") or "CNY"),
        "trip_type": str(policy.get("tripType") or ""),
        "supplier": str(policy.get("supplierName") or ""),
        "product": str(policy.get("productName") or ""),
        "product_desc": str(policy.get("productDesc") or ""),
        "fare_type": str(policy.get("fareType") or ""),
    }
    flight_key = (norm["flight_no"], dep_time, arr_time, dep_airport, arr_airport)
    cabin_key = (booking_class, base_cabin, norm["product"],
                 norm["supplier"], norm["fare_type"])
    return norm, flight_key, cabin_key


def _offer_price(policy):
    for key in ("totalPrice", "adultSettlementPrice", "adultTicketPrice"):
        p = _to_float(policy.get(key))
        if p is not None:
            return p
    return None


def _offer_parts(policy):
    if not isinstance(policy, dict):
        return None
    segs = [s for s in (policy.get("segments") or []) if isinstance(s, dict)]
    if not segs:
        return None
    first, last = segs[0], segs[-1]
    return {
        "flight_no": "/".join(str(s.get("flightNo") or "").strip()
                              for s in segs if s.get("flightNo")),
        "dep_time": _fmt_dt(first.get("depTime")),
        "arr_time": _fmt_dt(last.get("arrTime")),
        "dep_airport": str(first.get("depAirport") or "").upper(),
        "arr_airport": str(last.get("arrAirport") or "").upper(),
        "adult_cabin": str(policy.get("adultCabin") or "").upper(),
        "base_cabin": str(first.get("baseCabin")
                          or policy.get("baseCabin") or "").upper(),
        "product": str(policy.get("productName") or ""),
        "supplier": str(policy.get("supplierName") or ""),
        "fare_type": str(policy.get("fareType") or ""),
        "offer_id": str(policy.get("offerId") or ""),
        "remaining": policy.get("remainingSeats"),
    }


def _offer_match_score(old_raw, new_raw):
    if not isinstance(old_raw, dict) or not isinstance(new_raw, dict):
        return 0
    old_id = str(old_raw.get("offerId") or "")
    new_id = str(new_raw.get("offerId") or "")
    if old_id and new_id and old_id == new_id:
        return 100
    a = _offer_parts(old_raw)
    b = _offer_parts(new_raw)
    if not a or not b:
        return 0
    flight_same = (
        a["flight_no"] == b["flight_no"]
        and a["dep_time"] == b["dep_time"]
        and a["arr_time"] == b["arr_time"]
        and a["dep_airport"] == b["dep_airport"]
        and a["arr_airport"] == b["arr_airport"]
    )
    if not flight_same:
        return 0
    if a["adult_cabin"] != b["adult_cabin"]:
        # 销售舱位都不同：不自动换成用户未选的舱位
        return 30
    base_same = a["base_cabin"] == b["base_cabin"]
    product_same = a["product"] == b["product"]
    supplier_same = a["supplier"] == b["supplier"]
    fare_same = a["fare_type"] == b["fare_type"]
    if base_same and product_same and supplier_same and fare_same:
        return 90
    if base_same and product_same and supplier_same:
        return 80
    if base_same:
        return 70
    return 60


def _pick_matching_offer(policies, old_raw):
    best = None
    for pol in policies:
        if not isinstance(pol, dict):
            continue
        rem = pol.get("remainingSeats")
        if rem is not None:
            try:
                if int(rem) <= 0:
                    continue
            except (TypeError, ValueError):
                pass
        score = _offer_match_score(old_raw, pol)
        if score < 60:
            continue
        price = _offer_price(pol)
        if price is None:
            continue
        cand = (score, -price, pol)
        if best is None or cand[:2] > best[:2]:
            best = cand
    return (best[2], best[0]) if best else (None, 0)


def _purge_searches(now=None):
    now = now or _now()
    for key in [k for k, v in _SEARCHES.items()
                if float(v.get("expires_at") or 0) <= now]:
        _SEARCHES.pop(key, None)


def _remember_search(entry):
    with _SEARCH_LOCK:
        _purge_searches()
        if len(_SEARCHES) >= MAX_SEARCH_SESSIONS:
            oldest = min(_SEARCHES,
                         key=lambda k: _SEARCHES[k].get("created_at", 0))
            _SEARCHES.pop(oldest, None)
        _SEARCHES[entry["search_id"]] = entry


# ----------------------------------------------------------------------
# 上游与订单存储
# ----------------------------------------------------------------------

def _upstream_search(dep_code, arr_code, date_s):
    if not UPSTREAM_BASE or not UPSTREAM_TOKEN:
        raise AdapterError("订票服务尚未配置上游查价接口", "NOT_CONFIGURED")
    url = UPSTREAM_BASE + QUOTE_PATH
    headers = {
        "Content-Type": "application/json",
        "Authorization": "Bearer " + UPSTREAM_TOKEN,
    }
    payload = {
        "orderRegionType": 1,
        "depCityCode": dep_code,
        "arrCityCode": arr_code,
        "date": date_s,
    }
    if SEARCH_CHANNEL_CODE:
        payload["channelCode"] = SEARCH_CHANNEL_CODE
    try:
        resp = requests.post(url, headers=headers, json=payload,
                             timeout=UPSTREAM_TIMEOUT)
    except requests.Timeout:
        raise AdapterError("查价服务响应超时，请稍后再试", "UPSTREAM_TIMEOUT")
    except requests.RequestException:
        raise AdapterError("查价服务暂时无法连接，请稍后再试",
                           "UPSTREAM_UNAVAILABLE")
    if resp.status_code in (401, 403):
        raise AdapterError("查价服务鉴权失败，请联系管理员", "UPSTREAM_AUTH")
    if resp.status_code >= 500:
        raise AdapterError("查价服务暂时不可用，请稍后再试",
                           "UPSTREAM_UNAVAILABLE")
    if resp.status_code >= 400:
        raise AdapterError("查价请求被拒绝，请检查城市和日期", "UPSTREAM_REJECTED")
    try:
        data = resp.json()
    except ValueError:
        raise AdapterError("查价服务返回格式异常", "UPSTREAM_BAD_RESPONSE")
    if not isinstance(data, dict):
        raise AdapterError("查价服务返回格式异常", "UPSTREAM_BAD_RESPONSE")
    if str(data.get("code")) != "0":
        msg = str(data.get("msg") or data.get("message") or "查价失败")[:200]
        raise AdapterError(f"查价失败：{msg}", "UPSTREAM_ERROR")
    return data


def _policies_from_upstream(data):
    d = data.get("data") or {}
    policies = d.get("policies") if isinstance(d, dict) else None
    if not isinstance(policies, list):
        policies = []
    total = d.get("total") if isinstance(d, dict) else len(policies)
    try:
        total = int(total)
    except (TypeError, ValueError):
        total = len(policies)
    return policies, total


def _upstream_headers():
    return {
        "Content-Type": "application/json; charset=utf-8",
        "Authorization": "Bearer " + UPSTREAM_TOKEN,
    }


def _upstream_post_json(path, payload, action, timeout=None):
    """POST 聚合开放接口，校验统一信封并返回 data。

    真实创单/验价/支付/出票/查单统一走这里；错误码交给上层转成用户可读
    提示。订单类写接口按 procurementNo 幂等，调用方不得随意更换单号。
    """
    if not UPSTREAM_BASE or not UPSTREAM_TOKEN:
        raise AdapterError(f"{action}服务尚未配置上游接口", "NOT_CONFIGURED")
    url = UPSTREAM_BASE + path
    try:
        resp = requests.post(
            url, headers=_upstream_headers(), json=payload or {},
            timeout=float(timeout or UPSTREAM_TIMEOUT))
    except requests.Timeout:
        raise AdapterError(f"{action}服务响应超时，请稍后再试", "UPSTREAM_TIMEOUT")
    except requests.RequestException:
        raise AdapterError(f"{action}服务暂时无法连接，请稍后再试",
                           "UPSTREAM_UNAVAILABLE")
    if resp.status_code in (401, 403):
        raise AdapterError(f"{action}服务鉴权失败，请联系管理员", "UPSTREAM_AUTH")
    if resp.status_code >= 500:
        raise AdapterError(f"{action}服务暂时不可用，请稍后再试",
                           "UPSTREAM_UNAVAILABLE")
    if resp.status_code >= 400:
        raise AdapterError(f"{action}请求被拒绝，请检查参数或稍后重试",
                           "UPSTREAM_REJECTED")
    try:
        envelope = resp.json()
    except ValueError:
        raise AdapterError(f"{action}服务返回格式异常", "UPSTREAM_BAD_RESPONSE")
    if not isinstance(envelope, dict):
        raise AdapterError(f"{action}服务返回格式异常", "UPSTREAM_BAD_RESPONSE")
    if str(envelope.get("code")) != "0":
        msg = str(envelope.get("msg") or envelope.get("message")
                  or f"{action}失败")[:240]
        raise AdapterError(f"{action}失败：{msg}", "UPSTREAM_ERROR")
    data = envelope.get("data")
    return data if isinstance(data, dict) else {}


def _upstream_verify_quote(procurement_no, raw_offer, old_price):
    """验价。返回 {price_changed,total_price,currency,offer_id,raw}。"""
    if not isinstance(raw_offer, dict):
        raise AdapterError("报价数据缺失，请重新查票", "OFFER_UNREADABLE")
    offer_id = str(raw_offer.get("offerId")
                   or (raw_offer.get("supplierOfferData") or {}).get("offerToken")
                   or "")
    if not offer_id:
        raise AdapterError("报价缺少 offerId，请重新查票", "OFFER_UNREADABLE")
    currency = str(raw_offer.get("currency") or "CNY")
    body = {
        "procurementNo": procurement_no,
        "offer": {
            "offerId": offer_id,
            "totalPrice": old_price,
            "currency": currency,
        },
    }
    data = _upstream_post_json(VERIFY_PATH, body, "验价")
    new_price = _to_float(data.get("totalPrice"))
    if new_price is None:
        new_price = _to_float(data.get("adultSettlementPrice"))
    if new_price is None:
        new_price = old_price
    new_currency = str(data.get("currency") or currency)
    changed = data.get("priceChanged")
    if isinstance(changed, str):
        changed = changed.strip().lower() in ("1", "true", "yes")
    if changed is None:
        changed = abs(float(new_price) - float(old_price)) > PRICE_EPS
    try:
        changed = bool(changed)
    except Exception:
        changed = False
    if abs(float(new_price) - float(old_price)) > PRICE_EPS:
        changed = True
    new_offer_id = str(
        data.get("offerId")
        or (data.get("offer") or {}).get("offerId")
        or (data.get("supplierOfferData") or {}).get("offerToken")
        or offer_id)
    return {
        "price_changed": changed,
        "total_price": round(float(new_price), 2),
        "currency": new_currency,
        "offer_id": new_offer_id,
        "raw": data,
    }


def _decrypt_passenger(row):
    raw = _decrypt_secret((row or {}).get("passenger_enc") or "")
    if not raw:
        raise AdapterError("乘机人信息无法读取，请重新准备订单", "PASSENGER_UNREADABLE")
    try:
        passenger = json.loads(raw)
    except Exception:
        raise AdapterError("乘机人信息损坏，请重新准备订单", "PASSENGER_UNREADABLE")
    if not isinstance(passenger, dict):
        raise AdapterError("乘机人信息损坏，请重新准备订单", "PASSENGER_UNREADABLE")
    return passenger


def _build_flights(policies):
    groups = {}
    for pol in policies:
        res = _normalize_policy(pol)
        if not res:
            continue
        norm, fkey, ckey = res
        g = groups.setdefault(fkey, {})
        cur = g.get(ckey)
        if cur is None or norm["price"] < cur[0]["price"]:
            g[ckey] = (norm, pol)
    flights = []
    for fkey, offer_map in groups.items():
        offers = sorted(offer_map.values(),
                        key=lambda t: (t[0]["price"], t[0]["dep_time"]))
        offers = offers[:MAX_CABINS_PER_FLIGHT]
        if not offers:
            continue
        low = offers[0][0]
        summary = {
            "flight_no": low["flight_no"],
            "carrier": low["carrier"],
            "dep_airport": low["dep_airport"],
            "dep_airport_name": low["dep_airport_name"],
            "arr_airport": low["arr_airport"],
            "arr_airport_name": low["arr_airport_name"],
            "dep_terminal": low["dep_terminal"],
            "arr_terminal": low["arr_terminal"],
            "dep_time": low["dep_time"],
            "arr_time": low["arr_time"],
            "dep_hhmm": low["dep_hhmm"],
            "arr_hhmm": low["arr_hhmm"],
            "stops": low["stops"],
            "segments_count": low["segments_count"],
            "stops_label": low["stops_label"],
            "via": low["via"],
            "lowest_price": low["price"],
            "lowest_cabin_class": low["cabin_class"],
            "lowest_booking_class": low["booking_class"],
            "currency": low["currency"],
            "cabin_count": len(offers),
        }
        flight_offers = [
            {"cabin_id": f"c{i}", "norm": norm, "raw": pol}
            for i, (norm, pol) in enumerate(offers, start=1)
        ]
        flights.append({"summary": summary, "offers": flight_offers})
    flights.sort(key=lambda f: (f["summary"]["lowest_price"],
                                f["summary"]["dep_time"]))
    for i, fl in enumerate(flights, start=1):
        fl["flight_id"] = f"f{i}"
    return flights


def _init_db():
    os.makedirs(DATA_DIR, exist_ok=True)
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS orders (
                    booking_id TEXT PRIMARY KEY,
                    chat_ref TEXT NOT NULL,
                    status TEXT NOT NULL,
                    search_id TEXT,
                    candidate_id TEXT,
                    summary_json TEXT NOT NULL,
                    passenger_enc TEXT NOT NULL,
                    offer_enc TEXT NOT NULL,
                    confirm_hash TEXT NOT NULL,
                    created_at REAL NOT NULL,
                    expires_at REAL NOT NULL,
                    confirmed_at REAL,
                    reply TEXT,
                    procurement_no TEXT
                )
            """)
            # 旧库补列：真实聚合接口按 procurementNo 幂等，重试必须复用。
            try:
                cols = [r[1] for r in conn.execute(
                    "PRAGMA table_info(orders)").fetchall()]
                if "procurement_no" not in cols:
                    conn.execute(
                        "ALTER TABLE orders ADD COLUMN procurement_no TEXT")
            except Exception:
                pass
            conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_confirm_hash "
                         "ON orders(confirm_hash)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_chat "
                         "ON orders(chat_ref)")
            conn.execute("""
                CREATE TABLE IF NOT EXISTS chat_search (
                    chat_ref TEXT PRIMARY KEY,
                    search_id TEXT NOT NULL,
                    query_json TEXT NOT NULL,
                    last_page INTEGER NOT NULL,
                    last_time_slot TEXT NOT NULL,
                    refreshed_at REAL NOT NULL,
                    created_at REAL NOT NULL
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS chat_detail (
                    chat_ref TEXT PRIMARY KEY,
                    detail_enc TEXT NOT NULL,
                    updated_at REAL NOT NULL
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS order_fulfillment (
                    booking_id TEXT PRIMARY KEY,
                    chat_ref TEXT NOT NULL,
                    order_no TEXT NOT NULL,
                    status TEXT NOT NULL,
                    qr_file TEXT,
                    payment_ref TEXT,
                    payment_token_hash TEXT,
                    created_at REAL NOT NULL,
                    paid_at REAL,
                    ticketed_at REAL,
                    ticket_no TEXT,
                    ticket_json TEXT,
                    query_json TEXT,
                    updated_at REAL NOT NULL
                )
            """)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_fulfillment_chat "
                         "ON order_fulfillment(chat_ref)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_fulfillment_order "
                         "ON order_fulfillment(order_no)")
            conn.commit()
        finally:
            conn.close()


def _db_insert_order(booking_id, chat_ref, search_id, flight_id, cabin_id,
                     summary, passenger_enc, offer_enc, confirm_hash,
                     created_at, expires_at):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute(
                "INSERT INTO orders (booking_id, chat_ref, status, search_id, "
                "candidate_id, summary_json, passenger_enc, offer_enc, "
                "confirm_hash, created_at, expires_at) "
                "VALUES (?, ?, 'prepared', ?, ?, ?, ?, ?, ?, ?, ?)",
                (booking_id, chat_ref, search_id,
                 f"{flight_id}/{cabin_id}",
                 json.dumps(summary, ensure_ascii=False),
                 passenger_enc, offer_enc, confirm_hash,
                 created_at, expires_at))
            conn.commit()
        finally:
            conn.close()


def _db_get_by_confirm(confirm_token):
    h = hashlib.sha256(str(confirm_token).encode("utf-8")).hexdigest()
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM orders WHERE confirm_hash = ?", (h,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_mark_recorded(booking_id, reply, offer_enc=None, summary_json=None):
    now = _now()
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            if offer_enc is None and summary_json is None:
                conn.execute(
                    "UPDATE orders SET status = 'recorded', confirmed_at = ?, "
                    "reply = ? WHERE booking_id = ? AND status = 'prepared'",
                    (now, reply, booking_id))
            else:
                sets = ["status = 'recorded'", "confirmed_at = ?", "reply = ?"]
                vals = [now, reply]
                if offer_enc is not None:
                    sets.append("offer_enc = ?")
                    vals.append(offer_enc)
                if summary_json is not None:
                    sets.append("summary_json = ?")
                    vals.append(summary_json)
                vals.append(booking_id)
                conn.execute(
                    "UPDATE orders SET " + ", ".join(sets)
                    + " WHERE booking_id = ?", vals)
            conn.commit()
        finally:
            conn.close()


def _db_update_prepared(booking_id, offer_enc, summary_json,
                        confirm_hash, expires_at):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute(
                "UPDATE orders SET offer_enc = ?, summary_json = ?, "
                "confirm_hash = ?, expires_at = ?, status = 'prepared' "
                "WHERE booking_id = ?",
                (offer_enc, summary_json, confirm_hash, expires_at, booking_id))
            conn.commit()
        finally:
            conn.close()


def _db_set_status(booking_id, status, reply=None):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            if reply is None:
                conn.execute(
                    "UPDATE orders SET status = ? WHERE booking_id = ?",
                    (status, booking_id))
            else:
                conn.execute(
                    "UPDATE orders SET status = ?, reply = ? "
                    "WHERE booking_id = ?", (status, reply, booking_id))
            conn.commit()
        finally:
            conn.close()


def _db_get_order(booking_id):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM orders WHERE booking_id = ?",
                (booking_id,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_save_chat_search(chat_ref, search_id, query, last_page,
                         last_time_slot, refreshed_at, created_at):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute(
                "INSERT OR REPLACE INTO chat_search "
                "(chat_ref, search_id, query_json, last_page, last_time_slot, "
                "refreshed_at, created_at) VALUES (?, ?, ?, ?, ?, ?, ?)",
                (chat_ref, search_id, json.dumps(query, ensure_ascii=False),
                 int(last_page), str(last_time_slot), float(refreshed_at),
                 float(created_at)))
            conn.commit()
        finally:
            conn.close()


def _db_get_chat_search(chat_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM chat_search WHERE chat_ref = ?",
                (chat_ref,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_touch_chat_search(chat_ref, page, time_slot, refreshed_at=None):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            if refreshed_at is None:
                conn.execute(
                    "UPDATE chat_search SET last_page = ?, last_time_slot = ? "
                    "WHERE chat_ref = ?",
                    (int(page), str(time_slot), chat_ref))
            else:
                conn.execute(
                    "UPDATE chat_search SET last_page = ?, last_time_slot = ?, "
                    "refreshed_at = ? WHERE chat_ref = ?",
                    (int(page), str(time_slot), float(refreshed_at), chat_ref))
            conn.commit()
        finally:
            conn.close()


def _db_delete_chat_search(chat_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute("DELETE FROM chat_search WHERE chat_ref = ?", (chat_ref,))
            conn.commit()
        finally:
            conn.close()


def _db_save_chat_detail(chat_ref, detail_enc):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute(
                "INSERT OR REPLACE INTO chat_detail "
                "(chat_ref, detail_enc, updated_at) VALUES (?, ?, ?)",
                (chat_ref, detail_enc, _now()))
            conn.commit()
        finally:
            conn.close()


def _db_get_chat_detail(chat_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM chat_detail WHERE chat_ref = ?",
                (chat_ref,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_clear_chat_detail(chat_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute("DELETE FROM chat_detail WHERE chat_ref = ?", (chat_ref,))
            conn.commit()
        finally:
            conn.close()


def _db_supersede_prepared(chat_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute(
                "UPDATE orders SET status = 'superseded' "
                "WHERE chat_ref = ? AND status = 'prepared'", (chat_ref,))
            conn.commit()
        finally:
            conn.close()


def _db_get_latest_prepared(chat_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM orders WHERE chat_ref = ? AND status = 'prepared' "
                "ORDER BY created_at DESC LIMIT 1", (chat_ref,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_get_recent_recorded(chat_ref, window_seconds=120):
    cutoff = _now() - float(window_seconds)
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM orders WHERE chat_ref = ? "
                "AND status IN ('recorded', 'submitted') "
                "AND confirmed_at >= ? ORDER BY confirmed_at DESC LIMIT 1",
                (chat_ref, cutoff)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_get_latest_order(chat_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM orders WHERE chat_ref = ? "
                "ORDER BY created_at DESC LIMIT 1", (chat_ref,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_update_order_state(booking_id, status, reply=None, confirmed_at=None):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            sets = ["status = ?"]
            vals = [status]
            if reply is not None:
                sets.append("reply = ?")
                vals.append(reply)
            if confirmed_at is not None:
                sets.append("confirmed_at = ?")
                vals.append(float(confirmed_at))
            vals.append(booking_id)
            conn.execute(
                "UPDATE orders SET " + ", ".join(sets)
                + " WHERE booking_id = ?", vals)
            conn.commit()
        finally:
            conn.close()


def _db_set_procurement_no(booking_id, procurement_no):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute(
                "UPDATE orders SET procurement_no = ? WHERE booking_id = ?",
                (str(procurement_no), booking_id))
            conn.commit()
        finally:
            conn.close()


def _db_save_fulfillment(booking_id, chat_ref, order_no, status, qr_file,
                         payment_ref, payment_token_hash, created_at):
    now = _now()
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute(
                "INSERT OR REPLACE INTO order_fulfillment "
                "(booking_id, chat_ref, order_no, status, qr_file, payment_ref, "
                "payment_token_hash, created_at, updated_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (booking_id, chat_ref, order_no, status, qr_file, payment_ref,
                 payment_token_hash, float(created_at), now))
            conn.commit()
        finally:
            conn.close()


def _db_get_fulfillment(booking_id):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM order_fulfillment WHERE booking_id = ?",
                (booking_id,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_get_fulfillment_by_ref(payment_ref):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM order_fulfillment WHERE payment_ref = ?",
                (payment_ref,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_get_latest_fulfillment(chat_ref, status=None):
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            if status:
                row = conn.execute(
                    "SELECT * FROM order_fulfillment WHERE chat_ref = ? "
                    "AND status = ? ORDER BY updated_at DESC LIMIT 1",
                    (chat_ref, status)).fetchone()
            else:
                row = conn.execute(
                    "SELECT * FROM order_fulfillment WHERE chat_ref = ? "
                    "ORDER BY updated_at DESC LIMIT 1", (chat_ref,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def _db_update_fulfillment(booking_id, **fields):
    allowed = ("status", "qr_file", "paid_at", "ticketed_at", "ticket_no",
               "ticket_json", "query_json")
    sets, vals = [], []
    for k, v in fields.items():
        if k not in allowed:
            continue
        sets.append(k + " = ?")
        vals.append(v)
    if not sets:
        return
    sets.append("updated_at = ?")
    vals.append(_now())
    vals.append(booking_id)
    with _DB_LOCK:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute("UPDATE order_fulfillment SET " + ", ".join(sets)
                         + " WHERE booking_id = ?", vals)
            conn.commit()
        finally:
            conn.close()


def _public_order(row):
    try:
        summary = json.loads(row.get("summary_json") or "{}")
    except Exception:
        summary = {}
    return {
        "booking_id": row.get("booking_id"),
        "status": row.get("status"),
        "created_at": row.get("created_at"),
        "confirmed_at": row.get("confirmed_at"),
        "summary": summary,
        "reply": row.get("reply") or "",
        "order_mode": ORDER_MODE,
    }


def _submit_upstream_order(booking_row):  # pragma: no cover - 预留入口
    """真实下单接口接入点（旧 v0.3 占位，保留兼容）。

    新流程请替换下面的 ``_upstream_create_order`` / ``_upstream_query_order`` /
    ``_upstream_issue_ticket``；第一版 order_mode=stub 时不调用本函数。
    """
    raise AdapterError("真实下单接口尚未接入，请联系管理员配置", "ORDER_NOT_CONFIGURED")


# ----------------------------------------------------------------------
# 创单 / 支付（模拟）/ 出票 / 查单
# ----------------------------------------------------------------------

def _new_order_no():
    return ("XL" + datetime.now().strftime("%y%m%d%H%M%S")
            + secrets.token_hex(2).upper())


def _new_payment_ref():
    return "PAY" + secrets.token_hex(6).upper()


def _new_ticket_no(order_no):
    return "TKT" + str(order_no or "")[-8:] + secrets.token_hex(2).upper()


_LAN_IP_CACHE = None


def _lan_ip():
    """给手机扫码用的本机局域网 IPv4（避免 127/169.254 与 WSL/Hyper-V）。"""
    global _LAN_IP_CACHE
    if _LAN_IP_CACHE:
        return _LAN_IP_CACHE
    candidates = []
    try:
        host_ip = socket.gethostbyname(socket.gethostname())
        if host_ip and not host_ip.startswith(("127.", "169.254.")):
            candidates.append((1, host_ip))
    except Exception:
        pass
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            s.connect(("8.8.8.8", 80))
            ip = s.getsockname()[0]
            if ip and not ip.startswith(("127.", "169.254.")):
                candidates.append((1, ip))
        finally:
            s.close()
    except Exception:
        pass
    if not candidates:
        raise AdapterError("无法检测本机局域网 IP，请配置 payment_page_base_url",
                           "PAYMENT_PAGE_NOT_CONFIGURED")
    candidates.sort(key=lambda x: (x[1].startswith("192.168."),
                                   x[1].startswith("10."), x[0]), reverse=True)
    _LAN_IP_CACHE = candidates[0][1]
    return _LAN_IP_CACHE


def _payment_page_base():
    if PAYMENT_PAGE_BASE:
        return PAYMENT_PAGE_BASE
    return f"http://{_lan_ip()}:{PAYMENT_PAGE_PORT}"


def _payment_page_url(payment_ref):
    return f"{_payment_page_base()}/pay/{payment_ref}"


def _make_mock_payment_qr(order_no, summary, payment_ref):
    """生成模拟支付二维码 PNG，返回相对 media_dir 的路径。

    接入真实支付接口后，这里应改为保存上游返回的二维码/支付链接；当前只
    生成一个可扫码核对订单信息的占位二维码，支付确认由聊天里的“已支付”
    触发（订单确认时再验价/创单）。
    """
    if PAYMENT_MODE != "mock":
        raise AdapterError("真实支付接口尚未接入，请联系管理员配置",
                           "PAYMENT_NOT_CONFIGURED")
    if not MEDIA_DIR:
        raise AdapterError("支付二维码目录未配置（media_dir）", "QR_NOT_CONFIGURED")
    try:
        import qrcode
    except Exception:
        raise AdapterError("支付二维码库 qrcode 未安装", "QR_NOT_CONFIGURED")
    flight = summary.get("flight_no") or ""
    date_label = summary.get("date_label") or summary.get("date") or ""
    dep = summary.get("dep_time") or ""
    arr = summary.get("arr_time") or ""
    if len(dep) >= 16:
        dep = dep[11:16]
    if len(arr) >= 16:
        arr = arr[11:16]
    price = summary.get("price")
    try:
        amount = f"{float(price):.2f}"
    except (TypeError, ValueError):
        amount = str(price or "")
    passenger = summary.get("passenger_name") or ""
    route = summary.get("route_label") or ""
    # 微信“扫一扫”对纯文本码会提示不支持；这里编码本机模拟支付页 URL，
    # 手机打开后可核对订单并点“确认支付（模拟）”。真实支付接入后，这里换成
    # 真实支付链接/二维码。
    qr_text = _payment_page_url(payment_ref)
    try:
        qr = qrcode.QRCode(
            version=None,
            error_correction=qrcode.constants.ERROR_CORRECT_M,
            box_size=10, border=4)
        qr.add_data(qr_text)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        rel_dir = "tickets"
        abs_dir = os.path.join(MEDIA_DIR, rel_dir)
        os.makedirs(abs_dir, exist_ok=True)
        rel_file = f"{rel_dir}/pay_{order_no}.png"
        abs_file = os.path.join(MEDIA_DIR, rel_file)
        img.save(abs_file, format="PNG")
    except Exception as e:
        logger.error("生成模拟支付二维码失败: %s", e)
        raise AdapterError("支付二维码生成失败，请稍后再试", "QR_FAILED")
    return rel_file


def _upstream_create_order(row, offer_data, summary, procurement_no=None,
                           passenger=None):
    """创单。

    - stub：测试方，只生成内部订单号；
    - real：调用聚合接口 /order/create，按 procurementNo 幂等。
    返回 dict；order_no 始终是后续支付/出票/查单使用的 procurementNo。
    """
    if ORDER_MODE == "stub":
        return {"order_no": _new_order_no(), "status": "awaiting_payment"}
    if ORDER_MODE != "real":
        raise AdapterError("未知的订单模式", "ORDER_MODE_INVALID")
    proc = str(procurement_no or _new_order_no())
    raw_offer = (offer_data or {}).get("raw") or {}
    offer_id = str(raw_offer.get("offerId")
                   or (raw_offer.get("supplierOfferData") or {}).get("offerToken")
                   or "")
    if not offer_id:
        raise AdapterError("报价缺少 offerId，请重新查票", "OFFER_UNREADABLE")
    if passenger is None:
        passenger = _decrypt_passenger(row)
    pname = str(passenger.get("name") or summary.get("passenger_name") or "")
    pphone = str(passenger.get("phone") or "")
    pid = str(passenger.get("id_number") or "")
    id_type = str(passenger.get("id_type") or "ID").upper()
    cert_type = "NI" if id_type in ("ID", "ID_CARD", "IDCARD") else id_type
    price = _to_float(summary.get("price"))
    if price is None:
        price = _offer_price(raw_offer)
    if price is None:
        raise AdapterError("订单价格缺失，请重新查票", "OFFER_UNREADABLE")
    currency = str(summary.get("currency") or raw_offer.get("currency") or "CNY")
    payload = {
        "procurementNo": proc,
        "offer": {
            "offerId": offer_id,
            "totalPrice": price,
            "currency": currency,
        },
        "contact": {"name": pname, "mobile": pphone},
        "passengers": [{
            "passengerId": 1,
            "name": pname,
            "passengerTypeCode": "ADT",
            "certTypeCode": cert_type,
            "certNo": pid,
            "mobile": pphone,
        }],
    }
    data = _upstream_post_json(CREATE_PATH, payload, "创单")
    return {
        "order_no": proc,
        "procurement_no": proc,
        "platform_order_no": str(data.get("orderNo")
                                 or data.get("order_no") or ""),
        "status": str(data.get("status") or "awaiting_payment"),
        "raw": data,
    }


def _upstream_pay_order(procurement_no):
    """支付确认：聚合接口幂等标记支付确认（不是支付网关扣款）。"""
    if ORDER_MODE != "real":
        raise AdapterError("真实支付确认接口仅在 real 模式下可用",
                           "ORDER_MODE_INVALID")
    return _upstream_post_json(
        PAY_PATH, {"procurementNo": procurement_no}, "支付确认")


def _upstream_issue_order(procurement_no):
    """提交出票。出票结果以 /order/query 为准。"""
    if ORDER_MODE != "real":
        raise AdapterError("真实出票接口仅在 real 模式下可用",
                           "ORDER_MODE_INVALID")
    return _upstream_post_json(
        ISSUE_PATH, {"procurementNo": procurement_no}, "出票", timeout=60)


def _upstream_query_order(order_no, booking_id=None):
    """查单。

    - stub：读本地订单状态；
    - real：调用 /order/query（forceRefresh=true），返回聚合接口 data。
    """
    if ORDER_MODE == "real":
        return _upstream_post_json(
            QUERY_PATH, {"procurementNo": order_no, "forceRefresh": True},
            "查单", timeout=60)
    if ORDER_MODE != "stub":
        raise AdapterError("未知的订单模式", "ORDER_MODE_INVALID")
    row = _db_get_order(booking_id) if booking_id else None
    fulfill = _db_get_fulfillment(booking_id) if booking_id else None
    status = (fulfill or {}).get("status") or (row or {}).get("status") or "unknown"
    return {
        "order_no": order_no,
        "status": "已出票" if status == "ticketed" else status,
        "ticket_no": (fulfill or {}).get("ticket_no") or "",
    }


def _upstream_issue_ticket(order_no, booking_id, summary):
    """出票接口接入点。第一版生成模拟电子票；真实出票 API 到位后替换。"""
    if ORDER_MODE != "stub":
        raise AdapterError("真实出票接口尚未接入，请联系管理员配置",
                           "TICKET_NOT_CONFIGURED")
    ticket_no = _new_ticket_no(order_no)
    return {
        "ticket_no": ticket_no,
        "order_no": order_no,
        "status": "已出票",
        "flight_no": summary.get("flight_no"),
        "date": summary.get("date"),
        "date_label": summary.get("date_label"),
        "route_label": summary.get("route_label"),
        "dep_time": summary.get("dep_time"),
        "arr_time": summary.get("arr_time"),
        "dep_airport_name": summary.get("dep_airport_name"),
        "arr_airport_name": summary.get("arr_airport_name"),
        "cabin_class": summary.get("cabin_class"),
        "booking_class": summary.get("booking_class"),
        "product": summary.get("product"),
        "passenger_name": summary.get("passenger_name"),
        "price": summary.get("price"),
        "currency": summary.get("currency") or "CNY",
    }


def _payment_payload(fulfill, summary):
    """模型/用户可见的支付信息（不包含内部上游令牌）。"""
    if not fulfill:
        return None
    return {
        "mode": PAYMENT_MODE,
        "order_mode": ORDER_MODE,
        "order_no": fulfill.get("order_no"),
        "amount": summary.get("price"),
        "currency": summary.get("currency") or "CNY",
        "qr_file": fulfill.get("qr_file") or "",
        "payment_ref": fulfill.get("payment_ref") or "",
    }


def _ticket_payload(fulfill, summary):
    """查单/出票返回的电子票摘要。"""
    if not fulfill:
        return None
    try:
        ticket = json.loads(fulfill.get("ticket_json") or "{}")
    except Exception:
        ticket = {}
    if not ticket:
        ticket = {
            "ticket_no": fulfill.get("ticket_no") or "",
            "order_no": fulfill.get("order_no") or "",
            "status": "已出票" if fulfill.get("status") == "ticketed" else fulfill.get("status"),
            "flight_no": summary.get("flight_no"),
            "date": summary.get("date"),
            "date_label": summary.get("date_label"),
            "route_label": summary.get("route_label"),
            "dep_time": summary.get("dep_time"),
            "arr_time": summary.get("arr_time"),
            "dep_airport_name": summary.get("dep_airport_name"),
            "arr_airport_name": summary.get("arr_airport_name"),
            "cabin_class": summary.get("cabin_class"),
            "booking_class": summary.get("booking_class"),
            "product": summary.get("product"),
            "passenger_name": summary.get("passenger_name"),
            "price": summary.get("price"),
            "currency": summary.get("currency") or "CNY",
        }
    return ticket


def _real_query_ticket(data, order_no, summary):
    """从聚合 /order/query 的 data 中提取真正出票的票号。"""
    if not isinstance(data, dict):
        return None, "", False
    status = str(data.get("status") or data.get("orderStatus")
                 or data.get("order_state") or "").strip().upper()
    tickets = (data.get("tickets") or data.get("etickets")
               or data.get("ticketList") or [])
    if isinstance(tickets, dict):
        tickets = [tickets]
    if not isinstance(tickets, list):
        tickets = []
    ticket_no = str(data.get("ticketNo") or data.get("eticketNo")
                    or data.get("ticket_no") or "")
    if not ticket_no:
        for t in tickets:
            if isinstance(t, dict):
                tn = t.get("ticketNo") or t.get("eticketNo") or t.get("ticket_no")
                if tn:
                    ticket_no = str(tn)
                    break
    failed = status in ("FAILED", "CANCELLED", "CANCELED", "CLOSED",
                        "REFUNDED", "VOID", "DEAD")
    issued = bool(ticket_no) and not failed and (
        not status or status in ("ISSUED", "SUCCESS", "TICKETED",
                                 "TICKET_ISSUED", "ETICKETED")
        or bool(tickets))
    if not issued:
        return None, status, failed
    platform_order_no = str(data.get("orderNo") or data.get("order_no")
                            or data.get("platformOrderNo")
                            or data.get("supplierOrderNo")
                            or data.get("openOrderNo") or "")
    pnr = str(data.get("pnr") or data.get("bigPnr") or data.get("PNR") or "")
    if not pnr:
        for t in tickets:
            if isinstance(t, dict) and (t.get("pnr") or t.get("PNR")):
                pnr = str(t.get("pnr") or t.get("PNR"))
                break
    ticket = {
        "ticket_no": ticket_no,
        "order_no": order_no,
        "platform_order_no": platform_order_no,
        "pnr": pnr,
        "status": "已出票",
        "raw_status": status,
        "flight_no": summary.get("flight_no"),
        "date": summary.get("date"),
        "date_label": summary.get("date_label"),
        "route_label": summary.get("route_label"),
        "dep_time": summary.get("dep_time"),
        "arr_time": summary.get("arr_time"),
        "dep_airport_name": summary.get("dep_airport_name"),
        "arr_airport_name": summary.get("arr_airport_name"),
        "cabin_class": summary.get("cabin_class"),
        "booking_class": summary.get("booking_class"),
        "product": summary.get("product"),
        "passenger_name": summary.get("passenger_name"),
        "price": summary.get("price"),
        "currency": summary.get("currency") or "CNY",
    }
    return ticket, status, False


def _real_query_brief(data, order_no, ticket=None):
    """给模型看的查单摘要（完整 query 存 DB，避免工具结果过大被截断）。"""
    data = data if isinstance(data, dict) else {}
    status = str(data.get("status") or data.get("orderStatus")
                 or data.get("order_state") or "")
    return {
        "procurement_no": order_no,
        "status": status,
        "order_no": str(data.get("orderNo") or data.get("order_no")
                        or data.get("supplierOrderNo")
                        or data.get("openOrderNo") or ""),
        "ticket_no": str((ticket or {}).get("ticket_no")
                         or data.get("ticketNo") or data.get("eticketNo") or ""),
        "pnr": str(data.get("pnr") or data.get("bigPnr")
                   or data.get("PNR") or ""),
    }


def _model_query_view(order_row, fulfill, summary=None):
    """查单返回给模型的 query 视图；真实模式压缩，完整内容留在 DB。"""
    try:
        raw = json.loads((fulfill or {}).get("query_json") or "{}")
    except Exception:
        raw = {}
    if ORDER_MODE != "real":
        return raw
    if summary is None:
        summary = _load_summary(order_row)
    ticket = _ticket_payload(fulfill, summary)
    return _real_query_brief(raw, (fulfill or {}).get("order_no") or "",
                             ticket)


def _instructions_payment(order_no, summary):
    if ORDER_MODE == "real":
        return (
            "用简洁中文告诉用户：收到预订信息，已通过聚合接口创建订单，订单号 {order_no}，"
            "请用微信扫一扫系统自动发出的支付二维码，在打开的页面点击「确认支付」；"
            "系统会调用聚合接口的支付确认、出票、查单。若页面打不开，可回复「已支付」兜底。"
            "页面是订单确认页，不是第三方支付平台的扣款页；不要声称已经真实扣款/出票，"
            "除非工具返回已出票票号。不要调用 send_file，不要展示二维码路径。"
            "若 payment_qr_sent=false，如实告知二维码发送失败。"
        ).format(order_no=order_no)
    return (
        "用简洁中文告诉用户：收到预订信息，已创建订单，订单号 {order_no}，"
        "请用微信扫一扫系统自动发出的支付二维码，在打开的页面点击"
        "「确认支付（模拟）」；系统会自动等待并继续出票/查单。若页面打不开，"
        "可回复「已支付」兜底。当前是测试方模拟支付，二维码是模拟支付页 URL；"
        "不要调用 send_file；二维码由系统自动发送。即使 payment_qr_sent=false，"
        "也要如实告知用户二维码发送失败，不要声称已发送。"
    ).format(order_no=order_no)


def _instructions_ticket(ticket):
    if ORDER_MODE == "real":
        return (
            "聚合接口已返回真实出票票号：把订单号、票号、航班、日期/时间、"
            "机场、舱位、乘机人、含税总价、订单状态（已出票）用简洁中文告诉用户。"
            "不要额外承诺退改或提供未返回的信息。"
        )
    return (
        "支付已按模拟成功处理并已出票：把订单号、票号、航班、日期/时间、"
        "机场、舱位、乘机人、含税总价、订单状态（已出票）用简洁中文告诉用户。"
        "不要额外承诺真实支付/出票或提供未返回的信息。"
    )


# ----------------------------------------------------------------------
# 业务处理
# ----------------------------------------------------------------------

def _search_instructions(has_more, remaining, page_size, page_start, page_end,
                         total):
    """把格式纪律直接塞进工具结果，降低模型自由发挥导致格式跑偏。"""
    head = (f"当前显示 {page_size} 个航班"
            f"（第 {page_start}~{page_end} 班 / 共 {total} 班）：")
    example_number = page_start or 1
    tail = [
        f"回复序号看该航班舱位（如「{example_number}」）。",
    ]
    if has_more:
        tail.append(f"还有 {remaining} 班，说「看更多」翻下一批。")
    tail.append("想只看某个时段，直接说「上午」「下午」「晚上」，我再筛一遍。")
    tail.append("价格与余票为实时查询参考，以出票时为准。")
    return (
        "用一条纯文本消息、保留换行，按以下顺序输出："
        "第一行：{route_label} {date_label}；"
        f"第二行：{head}；"
        "每个航班两行：第一行「{number}. {flight_no} {dep_hhmm}-{arr_hhmm} "
        "{stops_label}」，第二行「{dep_airport_name} → {arr_airport_name} "
        "含税¥{lowest_price}/人起」；"
        + "".join(tail)
        + " 不要展示航站楼、不要展示余票数、不要展示 search_id/字段名/原始 JSON。"
    )


def _page_payload(entry, page, time_slot):
    slot_label, window = _normalize_slot(time_slot)
    all_flights = entry.get("flights") or []
    filtered = [f for f in all_flights
                if _in_slot((f.get("summary") or {}).get("dep_time"), window)]
    total = len(filtered)
    page = max(1, int(page))
    start = (page - 1) * PAGE_SIZE
    items = filtered[start:start + PAGE_SIZE]
    end = start + len(items)
    flights_out = []
    for offset, fl in enumerate(items, start=1):
        s = dict(fl.get("summary") or {})
        s["flight_id"] = fl.get("flight_id")
        s["number"] = start + offset
        s["cabin_count"] = len(fl.get("offers") or [])
        flights_out.append(s)
    has_more = end < total
    remaining = max(0, total - end)
    entry["last_page"] = page
    entry["last_time_slot"] = slot_label
    resp = {
        "ok": True,
        "search_id": entry["search_id"],
        "query": entry.get("query") or {},
        "date_label": (entry.get("query") or {}).get("date_label", ""),
        "route_label": (entry.get("query") or {}).get("route_label", ""),
        "time_slot": slot_label,
        "page": page,
        "page_size": PAGE_SIZE,
        "total_flights": total,
        "all_flights_total": entry.get("total_flights", len(all_flights)),
        "page_start": start + 1 if items else 0,
        "page_end": end,
        "has_more": has_more,
        "remaining": remaining,
        "flights": flights_out,
        "instructions": _search_instructions(
            has_more, remaining, len(items), start + 1 if items else 0,
            end, total),
    }
    if not items:
        if total == 0:
            resp["message"] = f"{slot_label}没有查到可售航班，请换日期、城市或时段。"
        else:
            resp["message"] = "这一页没有航班了，请说「看更多」前先确认上一页提示，或「换航班」重新查看。"
    return resp


def _create_search(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    from_input = _req_str(body, "from_city", "出发城市", 80)
    to_input = _req_str(body, "to_city", "到达城市", 80)
    date_s = _parse_date(_req_str(body, "date", "出发日期", 20))
    from_code, _ = _resolve_city(from_input, "dep")
    to_code, _ = _resolve_city(to_input, "arr")
    if from_code == to_code:
        raise AdapterError("出发城市和到达城市不能相同", "SAME_CITY")
    upstream = _upstream_search(from_code, to_code, date_s)
    policies, _total = _policies_from_upstream(upstream)
    flights = _build_flights(policies)
    from_name = _city_display_name(from_input, from_code)
    to_name = _city_display_name(to_input, to_code)
    query = {
        "from_city": from_input,
        "to_city": to_input,
        "from_city_name": from_name,
        "to_city_name": to_name,
        "from_code": from_code,
        "to_code": to_code,
        "date": date_s,
        "date_label": _date_label(date_s),
        "route_label": f"{from_name}→{to_name}",
        "region_type": 1,
    }
    now = _now()
    entry = {
        "search_id": "s_" + uuid.uuid4().hex[:16],
        "chat_ref": chat_ref,
        "created_at": now,
        "expires_at": now + SEARCH_TTL,
        "query": query,
        "flights": flights,
        "total_flights": len(flights),
        "last_page": 1,
        "last_time_slot": "全天",
    }
    _remember_search(entry)
    page_payload = _page_payload(entry, 1, "全天")
    if not flights:
        page_payload["message"] = "没有查到可售航班，请尝试其他日期或城市。"
    return page_payload


def handle_quotes(body):
    # 复用已有查价（看更多/筛选/换航班）优先：带 search_id
    search_id = str(body.get("search_id") or "").strip()
    if search_id:
        chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
        page = int(body.get("page") or 1)
        time_slot = body.get("time_slot")
        if time_slot is None:
            time_slot = "全天"
        with _SEARCH_LOCK:
            entry = _SEARCHES.get(search_id)
            if not entry:
                raise AdapterError("查价结果不存在或已过期，请重新查票。",
                                   "SEARCH_EXPIRED")
            if entry.get("chat_ref") != chat_ref:
                raise AdapterError("查价结果不属于当前会话，请重新查票。",
                                   "SEARCH_FORBIDDEN")
            if float(entry.get("expires_at") or 0) <= _now():
                _SEARCHES.pop(search_id, None)
                raise AdapterError("查价结果已过期，请重新查票。",
                                   "SEARCH_EXPIRED")
            return _page_payload(entry, page, time_slot)
    return _create_search(body)


def _drop_chat_searches(chat_ref, keep_id=None):
    with _SEARCH_LOCK:
        for key, ent in list(_SEARCHES.items()):
            if ent.get("chat_ref") == chat_ref and key != keep_id:
                _SEARCHES.pop(key, None)


def _build_search_entry(query, chat_ref, search_id, created_at,
                        last_page, last_time_slot):
    upstream = _upstream_search(query["from_code"], query["to_code"],
                                query["date"])
    policies, _total = _policies_from_upstream(upstream)
    flights = _build_flights(policies)
    now = _now()
    return {
        "search_id": search_id,
        "chat_ref": chat_ref,
        "created_at": float(created_at or now),
        "refreshed_at": now,
        "expires_at": float(created_at or now) + SEARCH_CONTEXT_TTL,
        "query": dict(query),
        "flights": flights,
        "total_flights": len(flights),
        "last_page": max(1, int(last_page or 1)),
        "last_time_slot": str(last_time_slot or "全天"),
    }


def _get_latest_search(chat_ref, refresh_if_stale=False):
    row = _db_get_chat_search(chat_ref)
    if not row:
        raise AdapterError(
            "还没有查票记录，请先告诉小漓出发城市、到达城市和出发日期。",
            "NO_SEARCH")
    now = _now()
    created_at = float(row.get("created_at") or now)
    if now - created_at > SEARCH_CONTEXT_TTL:
        _db_delete_chat_search(chat_ref)
        _db_clear_chat_detail(chat_ref)
        raise AdapterError(
            "查票记录已超过保留时间，请重新说一次出发城市、到达城市和日期。",
            "SEARCH_EXPIRED")
    try:
        query = json.loads(row.get("query_json") or "{}")
    except Exception:
        query = {}
    search_id = str(row.get("search_id") or "")
    last_page = int(row.get("last_page") or 1)
    last_slot = str(row.get("last_time_slot") or "全天")
    with _SEARCH_LOCK:
        entry = _SEARCHES.get(search_id)
    if entry is not None and entry.get("chat_ref") == chat_ref:
        if refresh_if_stale and now - float(row.get("refreshed_at") or 0) > SEARCH_PRICE_TTL:
            entry = _build_search_entry(query, chat_ref, search_id,
                                        created_at, last_page, last_slot)
            _remember_search(entry)
            _db_touch_chat_search(chat_ref, last_page, last_slot,
                                  refreshed_at=now)
        else:
            # 同步服务端的“当前页/时段”，模型不需要知道这些内部字段。
            entry["last_page"] = last_page
            entry["last_time_slot"] = last_slot
        return entry
    # 服务重启或缓存被清理：用保存的路线/日期/时段/页码自动重查。
    entry = _build_search_entry(query, chat_ref, search_id, created_at,
                                last_page, last_slot)
    _remember_search(entry)
    _db_touch_chat_search(chat_ref, last_page, last_slot, refreshed_at=now)
    logger.info("search resumed chat=%r search=%s %s->%s %s page=%s slot=%s",
                chat_ref, search_id, query.get("from_code"),
                query.get("to_code"), query.get("date"), last_page, last_slot)
    return entry


def _current_page_items(entry, page, time_slot):
    slot_label, window = _normalize_slot(time_slot)
    flights = entry.get("flights") or []
    filtered = [fl for fl in flights
                if _in_slot((fl.get("summary") or {}).get("dep_time"), window)]
    page = max(1, int(page or 1))
    start = (page - 1) * PAGE_SIZE
    items = filtered[start:start + PAGE_SIZE]
    return slot_label, filtered, page, start, items


def _search_instructions_v3(shown, page_start, page_end, total, has_more,
                            remaining, slot_label):
    head = (f"当前显示 {shown} 个航班"
            f"（第 {page_start}~{page_end} 班 / 共 {total} 班）：")
    example_number = page_start or 1
    tail = [f"回复序号看该航班舱位（如「{example_number}」）。"]
    if has_more:
        tail.append(f"还有 {remaining} 班，说「看更多」翻下一批。")
    tail.append("想只看某个时段，直接说「上午」「下午」「晚上」，我再筛一遍。")
    tail.append("价格与余票为实时查询参考，以出票时为准。")
    first_line = "{route_label} {date_label}"
    if slot_label and slot_label != "全天":
        first_line += f" · {slot_label}"
    return (
        "用一条纯文本消息、保留换行，按以下顺序输出："
        f"第一行：{first_line}；"
        f"第二行：{head}；"
        "每个航班两行：第一行「{number}. {flight_no} {dep_hhmm}-{arr_hhmm} "
        "{stops_label}」，第二行「{dep_airport_name} → {arr_airport_name} "
        "含税¥{lowest_price}/人起」；"
        + "".join(tail)
        + " 不要展示航站楼、不要展示余票数、不要展示内部字段/原始 JSON。"
    )


def _page_payload_v3(entry, page, time_slot):
    slot_label, filtered, page, start, items = _current_page_items(
        entry, page, time_slot)
    total = len(filtered)
    end = start + len(items)
    flights_out = []
    for offset, fl in enumerate(items, start=1):
        s = dict(fl.get("summary") or {})
        s["number"] = start + offset
        flights_out.append(s)
    has_more = end < total
    remaining = max(0, total - end)
    entry["last_page"] = page
    entry["last_time_slot"] = slot_label
    _db_touch_chat_search(entry["chat_ref"], page, slot_label)
    resp = {
        "ok": True,
        "query": entry.get("query") or {},
        "date_label": (entry.get("query") or {}).get("date_label", ""),
        "route_label": (entry.get("query") or {}).get("route_label", ""),
        "time_slot": slot_label,
        "page": page,
        "page_size": PAGE_SIZE,
        "total_flights": total,
        "all_flights_total": entry.get("total_flights", len(entry.get("flights") or [])),
        "page_start": start + 1 if items else 0,
        "page_end": end,
        "has_more": has_more,
        "remaining": remaining,
        "flights": flights_out,
        "instructions": _search_instructions_v3(
            len(items), start + 1 if items else 0, end, total, has_more,
            remaining, slot_label),
    }
    if not items:
        if total == 0:
            resp["message"] = f"{slot_label}没有查到可售航班，请换日期、城市或时段。"
        else:
            resp["message"] = "这一页没有航班了，请重新查看航班列表。"
    return resp


def _no_more_payload(entry):
    slot_label, window = _normalize_slot(entry.get("last_time_slot") or "全天")
    total = len([f for f in (entry.get("flights") or [])
                 if _in_slot((f.get("summary") or {}).get("dep_time"), window)])
    return {
        "ok": True,
        "date_label": (entry.get("query") or {}).get("date_label", ""),
        "route_label": (entry.get("query") or {}).get("route_label", ""),
        "time_slot": slot_label,
        "page": entry.get("last_page", 1),
        "page_size": PAGE_SIZE,
        "total_flights": total,
        "has_more": False,
        "remaining": 0,
        "flights": [],
        "message": "已经是最后一页了，没有更多航班。",
        "instructions": "直接告诉用户已经是最后一页、没有更多航班了；可建议换时段、换航班或重新查票。",
    }


def handle_search(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    from_input = _req_str(body, "from_city", "出发城市", 80)
    to_input = _req_str(body, "to_city", "到达城市", 80)
    date_s = _parse_date(_req_str(body, "date", "出发日期", 20))
    from_code, _ = _resolve_city(from_input, "dep")
    to_code, _ = _resolve_city(to_input, "arr")
    if from_code == to_code:
        raise AdapterError("出发城市和到达城市不能相同", "SAME_CITY")
    from_name = _city_display_name(from_input, from_code)
    to_name = _city_display_name(to_input, to_code)
    query = {
        "from_city": from_input,
        "to_city": to_input,
        "from_city_name": from_name,
        "to_city_name": to_name,
        "from_code": from_code,
        "to_code": to_code,
        "date": date_s,
        "date_label": _date_label(date_s),
        "route_label": f"{from_name}→{to_name}",
        "region_type": 1,
    }
    search_id = "s_" + uuid.uuid4().hex[:16]
    created_at = _now()
    entry = _build_search_entry(query, chat_ref, search_id, created_at,
                                1, "全天")
    _db_save_chat_search(chat_ref, search_id, query, 1, "全天",
                         entry["refreshed_at"], created_at)
    _db_supersede_prepared(chat_ref)
    _db_clear_chat_detail(chat_ref)
    _drop_chat_searches(chat_ref, keep_id=search_id)
    _remember_search(entry)
    logger.info("search chat=%r %s->%s %s total=%s",
                chat_ref, from_code, to_code, date_s,
                entry.get("total_flights"))
    return _page_payload_v3(entry, 1, "全天")


def handle_next(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    entry = _get_latest_search(chat_ref, refresh_if_stale=True)
    _db_supersede_prepared(chat_ref)
    _db_clear_chat_detail(chat_ref)
    slot_label, filtered, page, _start, _items = _current_page_items(
        entry, entry.get("last_page", 1), entry.get("last_time_slot") or "全天")
    total_pages = max(1, (len(filtered) + PAGE_SIZE - 1) // PAGE_SIZE)
    if page >= total_pages:
        return _no_more_payload(entry)
    return _page_payload_v3(entry, page + 1, slot_label)


def handle_filter(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    slot_raw = _req_str(body, "time_slot", "时段", 20)
    slot_label, _window = _normalize_slot(slot_raw)
    entry = _get_latest_search(chat_ref, refresh_if_stale=True)
    _db_supersede_prepared(chat_ref)
    _db_clear_chat_detail(chat_ref)
    return _page_payload_v3(entry, 1, slot_label)


def handle_back(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    entry = _get_latest_search(chat_ref, refresh_if_stale=True)
    _db_supersede_prepared(chat_ref)
    _db_clear_chat_detail(chat_ref)
    return _page_payload_v3(entry, 1, entry.get("last_time_slot") or "全天")


def _get_search_for_chat(search_id, chat_ref):
    with _SEARCH_LOCK:
        entry = _SEARCHES.get(search_id)
        if not entry:
            raise AdapterError("查价结果不存在或已过期，请重新查票。",
                               "SEARCH_EXPIRED")
        if entry.get("chat_ref") != chat_ref:
            raise AdapterError("查价结果不属于当前会话，请重新查票。",
                               "SEARCH_FORBIDDEN")
        if float(entry.get("expires_at") or 0) <= _now():
            _SEARCHES.pop(search_id, None)
            raise AdapterError("查价结果已过期，请重新查票。",
                               "SEARCH_EXPIRED")
        return entry


def _find_flight(entry, flight_id):
    for fl in entry.get("flights") or []:
        if fl.get("flight_id") == flight_id:
            return fl
    raise AdapterError("航班编号无效或查价结果已变化，请重新查看航班列表。",
                       "FLIGHT_NOT_FOUND")


def handle_flight_detail(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    try:
        number = int(str(body.get("number") or "").strip())
    except (TypeError, ValueError):
        raise AdapterError("请提供当前页显示的航班序号", "BAD_NUMBER")
    entry = _get_latest_search(chat_ref, refresh_if_stale=False)
    slot_label, _filtered, page, start, items = _current_page_items(
        entry, entry.get("last_page", 1), entry.get("last_time_slot") or "全天")
    offset = number - (start + 1)
    if offset < 0 or offset >= len(items):
        raise AdapterError(
            "这个序号不在当前页面。请先查看当前航班列表，再按显示的序号选择。",
            "BAD_NUMBER")
    fl = items[offset]
    flight_summary = dict(fl.get("summary") or {})
    cabins = []
    for idx, offer in enumerate(fl.get("offers") or [], start=1):
        norm = dict(offer.get("norm") or {})
        cabins.append({
            "cabin_number": idx,
            "norm": norm,
            "raw": offer.get("raw"),
        })
    snapshot = {
        "search_id": entry.get("search_id"),
        "query": dict(entry.get("query") or {}),
        "flight": flight_summary,
        "cabins": cabins,
        "selected": None,
    }
    try:
        detail_enc = _encrypt_secret(json.dumps(snapshot, ensure_ascii=False))
    except Exception as e:
        logger.error("加密舱位状态失败: %s", e)
        raise AdapterError("无法安全保存舱位信息，请稍后再试", "ENCRYPT_ERROR")
    _db_supersede_prepared(chat_ref)
    _db_save_chat_detail(chat_ref, detail_enc)
    query = snapshot["query"]
    cabins_out = []
    for cabin in cabins:
        n = dict(cabin["norm"])
        n["cabin_number"] = cabin["cabin_number"]
        cabins_out.append(n)
    logger.info("flight detail chat=%r flight=%s page=%s slot=%s",
                chat_ref, flight_summary.get("flight_no"), page, slot_label)
    return {
        "ok": True,
        "date_label": query.get("date_label", ""),
        "route_label": query.get("route_label", ""),
        "page": page,
        "time_slot": slot_label,
        "flight": flight_summary,
        "cabins": cabins_out,
        "instructions": (
            "用一条纯文本消息、保留换行，按以下顺序输出："
            "第一行：{route_label} {date_label} {flight_no} "
            "{dep_hhmm}-{arr_hhmm}；"
            "然后逐行列出 cabins：{cabin_number}. {cabin_class} {booking_class} · "
            "{product} 含税¥{price}（remaining_seats 小于10时在末尾加“ 余X张”）；"
            "最后一行：回复序号选舱位（如「1」）。说「换航班」可回航班列表重新选。"
            "不要展示航站楼、内部编号或原始JSON字段名。"
            "用户选定舱位序号后调用 ext_ticket_select_cabin，传入 cabin_number；"
            "然后请用户提供乘机人姓名、身份证号、手机号。"
        ),
    }


def _build_booking_summary(query, flight_summary, cabin_norm, passenger):
    return {
        "passenger_name": passenger["name"],
        "id_number_masked": _mask_id(passenger["id_number"]),
        "phone_masked": _mask_phone(passenger["phone"]),
        "flight_no": flight_summary.get("flight_no"),
        "date": query.get("date"),
        "date_label": query.get("date_label"),
        "route_label": query.get("route_label"),
        "dep_time": flight_summary.get("dep_time"),
        "arr_time": flight_summary.get("arr_time"),
        "dep_airport_name": flight_summary.get("dep_airport_name"),
        "arr_airport_name": flight_summary.get("arr_airport_name"),
        "dep_terminal": flight_summary.get("dep_terminal"),
        "arr_terminal": flight_summary.get("arr_terminal"),
        "stops_label": flight_summary.get("stops_label"),
        "cabin_class": cabin_norm.get("cabin_class"),
        "booking_class": cabin_norm.get("booking_class"),
        "product": cabin_norm.get("product"),
        "supplier": cabin_norm.get("supplier"),
        "price": cabin_norm.get("price"),
        "currency": cabin_norm.get("currency") or "CNY",
        "remaining_seats": cabin_norm.get("remaining_seats"),
    }


def _decrypt_detail(row):
    s = _decrypt_secret(row.get("detail_enc") or "")
    if not s:
        raise AdapterError("舱位信息无法读取，请重新选择航班。", "DETAIL_UNREADABLE")
    try:
        data = json.loads(s)
    except Exception:
        raise AdapterError("舱位信息损坏，请重新选择航班。", "DETAIL_UNREADABLE")
    if not isinstance(data, dict):
        raise AdapterError("舱位信息损坏，请重新选择航班。", "DETAIL_UNREADABLE")
    return data


def _selection_summary(query, flight_summary, cabin):
    return {
        "flight_no": flight_summary.get("flight_no"),
        "date": query.get("date"),
        "date_label": query.get("date_label"),
        "route_label": query.get("route_label"),
        "dep_time": flight_summary.get("dep_time"),
        "arr_time": flight_summary.get("arr_time"),
        "dep_airport_name": flight_summary.get("dep_airport_name"),
        "arr_airport_name": flight_summary.get("arr_airport_name"),
        "cabin_number": cabin.get("cabin_number"),
        "cabin_class": cabin.get("cabin_class"),
        "booking_class": cabin.get("booking_class"),
        "product": cabin.get("product"),
        "supplier": cabin.get("supplier"),
        "price": cabin.get("price"),
        "currency": cabin.get("currency") or "CNY",
        "remaining_seats": cabin.get("remaining_seats"),
    }


def handle_select_cabin(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    try:
        cabin_number = int(str(body.get("cabin_number") or "").strip())
    except (TypeError, ValueError):
        raise AdapterError("请提供舱位列表中的序号", "BAD_CABIN_NUMBER")
    row = _db_get_chat_detail(chat_ref)
    if not row:
        raise AdapterError("请先选择航班并查看舱位，再选择舱位。", "NO_DETAIL")
    if _now() - float(row.get("updated_at") or 0) > DETAIL_TTL:
        _db_clear_chat_detail(chat_ref)
        raise AdapterError("舱位信息已过期，请重新选择航班。", "DETAIL_EXPIRED")
    detail = _decrypt_detail(row)
    selected = None
    for cabin in detail.get("cabins") or []:
        if int(cabin.get("cabin_number") or 0) == cabin_number:
            selected = cabin
            break
    if selected is None:
        raise AdapterError("舱位序号无效，请重新选择舱位。", "CABIN_NOT_FOUND")
    selected = {
        "cabin_number": cabin_number,
        "norm": dict(selected.get("norm") or {}),
        "raw": selected.get("raw"),
    }
    if not isinstance(selected.get("raw"), dict):
        raise AdapterError("舱位报价数据不完整，请重新查询航班。", "CABIN_INVALID")
    detail["selected"] = selected
    try:
        _db_save_chat_detail(
            chat_ref, _encrypt_secret(json.dumps(detail, ensure_ascii=False)))
    except Exception as e:
        logger.error("保存舱位选择失败: %s", e)
        raise AdapterError("保存舱位选择失败，请稍后再试", "DB_ERROR")
    _db_supersede_prepared(chat_ref)
    query = detail.get("query") or {}
    flight_summary = detail.get("flight") or {}
    cabin_norm = selected["norm"]
    cabin_norm["cabin_number"] = cabin_number
    summary = _selection_summary(query, flight_summary, cabin_norm)
    logger.info("select cabin chat=%r flight=%s cabin=%s",
                chat_ref, flight_summary.get("flight_no"), cabin_number)
    return {
        "ok": True,
        "summary": summary,
        "instructions": (
            "用一条纯文本消息告诉用户：“已选：{cabin_class} {booking_class}，"
            "含税¥{price}，{supplier}出票。请提供乘机人姓名、身份证号、手机号；"
            "信息齐全后回复『预订』，我会在提交前再核验一次价格。”"
            "然后等用户提供乘机人信息。下一轮调用 ext_ticket_prepare_booking 时"
            "只需要传 passenger_name/id_number/phone，不需要再传舱位号。"
        ),
    }


def handle_prepare(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    if _as_bool(body.get("chat_is_group")):
        raise AdapterError("订票只能在私聊中进行，请私聊小漓完成订票。",
                           "PRIVATE_ONLY")
    name = _req_str(body, "passenger_name", "乘机人姓名", 40)
    if "\n" in name or "\r" in name:
        raise AdapterError("乘机人姓名包含非法字符", "BAD_NAME")
    id_type = _normalize_id_type(body.get("id_type") or "ID")
    id_number = _normalize_id_number(_req_str(body, "id_number", "身份证号", 30))
    phone = _normalize_phone(_req_str(body, "phone", "手机号", 30))
    detail_row = _db_get_chat_detail(chat_ref)
    if not detail_row:
        raise AdapterError("请先选择航班舱位，再提供乘机人信息。", "NO_DETAIL")
    if _now() - float(detail_row.get("updated_at") or 0) > DETAIL_TTL:
        _db_clear_chat_detail(chat_ref)
        raise AdapterError("舱位信息已过期，请重新选择航班。", "DETAIL_EXPIRED")
    detail = _decrypt_detail(detail_row)
    selected = detail.get("selected")
    if not selected or not isinstance(selected.get("raw"), dict):
        raise AdapterError("请先选择舱位，再提供乘机人信息。",
                           "NO_CABIN_SELECTED")
    query = dict(detail.get("query") or {})
    flight_summary = dict(detail.get("flight") or {})
    cabin_norm = dict(selected.get("norm") or {})
    raw = selected.get("raw")
    passenger = {
        "name": name, "id_type": id_type,
        "id_number": id_number, "phone": phone,
    }
    summary = _build_booking_summary(query, flight_summary,
                                     cabin_norm, passenger)
    summary["cabin_number"] = selected.get("cabin_number")
    booking_id = "bk_" + uuid.uuid4().hex[:16]
    created_at = _now()
    expires_at = created_at + CONFIRM_TTL
    try:
        passenger_enc = _encrypt_secret(
            json.dumps(passenger, ensure_ascii=False))
        offer_enc = _encrypt_secret(json.dumps({
            "query": query,
            "flight": flight_summary,
            "cabin": cabin_norm,
            "raw": raw,
        }, ensure_ascii=False))
    except Exception as e:
        logger.error("加密订单信息失败: %s", e)
        raise AdapterError("无法安全保存乘客信息，请联系管理员。",
                           "ENCRYPT_ERROR")
    try:
        _db_supersede_prepared(chat_ref)
        _db_insert_order(booking_id, chat_ref,
                         str(detail.get("search_id") or ""),
                         str(flight_summary.get("flight_no") or ""),
                         str(selected.get("cabin_number") or ""),
                         summary, passenger_enc, offer_enc, "",
                         created_at, expires_at)
    except Exception as e:
        logger.exception("写入订单失败: %s", e)
        raise AdapterError("保存订票信息失败，请稍后再试", "DB_ERROR")
    logger.info("prepare chat=%r booking=%s flight=%s cabin=%s "
                "flight_no=%s price=%s",
                chat_ref, booking_id, flight_summary.get("flight_no"),
                selected.get("cabin_number"), cabin_norm.get("flight_no"),
                cabin_norm.get("price"))
    return {
        "ok": True,
        "summary": summary,
        "instructions": (
            "把 summary 用简洁中文复述给用户：航班、日期、起降时间、机场、舱位、"
            "乘机人姓名/脱敏证件号/手机号、含税总价，并明确询问“请确认是否预订”。"
            "只有用户给出肯定、明确的确认后，才调用 ext_ticket_confirm_booking；"
            "调用时不需要传任何编号或凭证，不要自行提前确认。"
        ),
    }


def _decrypt_offer(raw_text):
    s = _decrypt_secret(raw_text)
    if not s:
        raise AdapterError("订单数据无法读取，请重新准备订单。", "OFFER_UNREADABLE")
    try:
        data = json.loads(s)
    except Exception:
        raise AdapterError("订单数据损坏，请重新准备订单。", "OFFER_UNREADABLE")
    if not isinstance(data, dict):
        raise AdapterError("订单数据损坏，请重新准备订单。", "OFFER_UNREADABLE")
    return data


def _load_summary(order_row):
    try:
        return json.loads((order_row or {}).get("summary_json") or "{}")
    except Exception:
        return {}


def _refresh_payment_qr(order_row, fulfill):
    """按当前局域网地址重生成待支付二维码（旧纯文本码/换了 IP 都兼容）。"""
    if not fulfill:
        return fulfill
    ref = fulfill.get("payment_ref") or ""
    if not ref:
        return fulfill
    summary = _load_summary(order_row)
    order_no = fulfill.get("order_no") or ""
    qr_file = _make_mock_payment_qr(order_no, summary, ref)
    if qr_file != (fulfill.get("qr_file") or ""):
        _db_update_fulfillment(fulfill.get("booking_id"), qr_file=qr_file)
        fulfill["qr_file"] = qr_file
    return fulfill


def _awaiting_payment_response(order_row, fulfill, idempotent=False):
    summary = _load_summary(order_row)
    payment = _payment_payload(fulfill, summary)
    return {
        "ok": True,
        "status": "awaiting_payment",
        "order_no": (fulfill or {}).get("order_no") or "",
        "price_changed": False,
        "revalidated": True,
        "price": summary.get("price"),
        "summary": summary,
        "payment": payment,
        "order_mode": ORDER_MODE,
        "idempotent": bool(idempotent),
        "instructions": _instructions_payment((fulfill or {}).get("order_no") or "", summary),
    }


def _ticketed_response(order_row, fulfill, idempotent=False):
    summary = _load_summary(order_row)
    ticket = _ticket_payload(fulfill, summary)
    return {
        "ok": True,
        "status": "ticketed",
        "order_no": (fulfill or {}).get("order_no") or "",
        "price_changed": False,
        "revalidated": True,
        "price": summary.get("price"),
        "summary": summary,
        "ticket": ticket,
        "order_mode": ORDER_MODE,
        "idempotent": bool(idempotent),
        "instructions": _instructions_ticket(ticket),
    }


def _real_complete_payment(chat_ref, order, fulfill, summary):
    """真实模式：/order/pay → /order/issue → 轮询 /order/query。

    页面确认只代表用户同意支付；这里才真正向聚合接口确认支付并提交出票。
    以 /order/query 的 status=ISSUED + tickets[].ticketNo 为唯一出票成功标准。
    """
    booking_id = order.get("booking_id")
    order_no = str(fulfill.get("order_no") or "")
    fstatus = str(fulfill.get("status") or "")
    now = _now()
    if fstatus == "awaiting_payment":
        _db_update_fulfillment(booking_id, status="paid", paid_at=now)
        _db_update_order_state(booking_id, "paid", "已支付，待出票")
        logger.info("real payment page confirmed chat=%r booking=%s "
                    "order=%s amount=%s", chat_ref, booking_id, order_no,
                    summary.get("price"))
    try:
        pay_data = _upstream_pay_order(order_no)
    except AdapterError:
        raise
    except Exception as e:
        logger.exception("真实支付确认失败: %s", e)
        raise AdapterError("聚合支付确认失败，请稍后重试", "PAY_FAILED")
    try:
        issue_data = _upstream_issue_order(order_no)
    except AdapterError:
        raise
    except Exception as e:
        logger.exception("真实出票提交失败: %s", e)
        raise AdapterError("提交出票失败，请稍后查单确认状态", "ISSUE_FAILED")

    deadline = time.time() + REAL_ISSUE_WAIT_SECONDS
    query_data = {}
    ticket = None
    status = ""
    while True:
        try:
            query_data = _upstream_query_order(order_no, booking_id)
        except AdapterError:
            if time.time() >= deadline:
                raise
            time.sleep(2)
            continue
        ticket, status, failed = _real_query_ticket(query_data, order_no, summary)
        if ticket:
            break
        if failed:
            _db_update_fulfillment(
                booking_id, query_json=json.dumps(query_data, ensure_ascii=False))
            _db_update_order_state(booking_id, "failed", f"出票失败({status})")
            raise AdapterError(
                f"聚合出票失败（{status}），请稍后发『查单』或联系管理员。",
                "TICKET_FAILED")
        if time.time() >= deadline:
            _db_update_fulfillment(
                booking_id, query_json=json.dumps(query_data, ensure_ascii=False))
            _db_update_order_state(booking_id, "processing", "出票处理中")
            resp = {
                "ok": True,
                "status": "processing",
                "order_no": order_no,
                "order_mode": "real",
                "price": summary.get("price"),
                "summary": summary,
                "ticket": None,
                "payment_confirmed": True,
                "issue_submitted": True,
                "pay_status": str(pay_data.get("status")
                                  or pay_data.get("orderStatus") or ""),
                "issue_status": str(issue_data.get("status")
                                    or issue_data.get("orderStatus") or ""),
                "query": _real_query_brief(query_data, order_no),
                "idempotent": False,
                "instructions": (
                    "支付确认已提交，聚合接口正在处理出票（status=processing）。"
                    "请告诉用户已经支付成功、正在出票，稍后发『查单』即可；"
                    "不要让用户重新扫码、重新预订或更换订单号。"
                ),
            }
            logger.info("real order processing chat=%r booking=%s order=%s",
                        chat_ref, booking_id, order_no)
            return resp
        time.sleep(2)

    ticket_no = str(ticket.get("ticket_no") or "")
    _db_update_fulfillment(
        booking_id, status="ticketed", ticketed_at=_now(),
        ticket_no=ticket_no,
        ticket_json=json.dumps(ticket, ensure_ascii=False),
        query_json=json.dumps(query_data, ensure_ascii=False))
    _db_update_order_state(booking_id, "ticketed", "已出票", confirmed_at=_now())
    fulfill = _db_get_fulfillment(booking_id) or fulfill
    order = _db_get_order(booking_id) or order
    resp = _ticketed_response(order, fulfill, False)
    resp["query"] = _real_query_brief(query_data, order_no, ticket)
    resp["payment_confirmed"] = True
    resp["issue_submitted"] = True
    resp["pay_status"] = str(pay_data.get("status")
                             or pay_data.get("orderStatus") or "")
    resp["issue_status"] = str(issue_data.get("status")
                               or issue_data.get("orderStatus") or "")
    logger.info("real order ticketed chat=%r booking=%s order=%s "
                "ticket=%s platform_order=%s", chat_ref, booking_id, order_no,
                ticket_no, ticket.get("platform_order_no"))
    return resp


def _handle_confirm_real(chat_ref, row):
    """真实聚合接口的确认流程：验价 → 创单 → 支付二维码。"""
    booking_id = row.get("booking_id")
    offer_data = _decrypt_offer(row.get("offer_enc") or "")
    old_raw = offer_data.get("raw") or {}
    old_cabin = offer_data.get("cabin") or {}
    old_price = _to_float(old_cabin.get("price"))
    if old_price is None:
        old_price = _offer_price(old_raw)
    if old_price is None:
        raise AdapterError("原订单价格数据缺失，请重新准备订单。",
                           "OFFER_UNREADABLE")
    old_summary = dict(json.loads(row.get("summary_json") or "{}"))
    procurement_no = str(row.get("procurement_no") or "").strip()
    if not procurement_no:
        procurement_no = _new_order_no()
        _db_set_procurement_no(booking_id, procurement_no)
    logger.info("real confirm verify chat=%r booking=%s proc=%s offer=%s",
                chat_ref, booking_id, procurement_no, old_raw.get("offerId"))
    verify = _upstream_verify_quote(procurement_no, old_raw, old_price)
    new_price = verify["total_price"]
    new_currency = verify["currency"]
    new_raw = dict(old_raw)
    new_raw["offerId"] = verify["offer_id"]
    new_raw["totalPrice"] = new_price
    new_raw["currency"] = new_currency
    new_cabin = dict(old_cabin)
    new_cabin["price"] = new_price
    new_cabin["currency"] = new_currency
    new_summary = dict(old_summary)
    new_summary["price"] = new_price
    new_summary["currency"] = new_currency
    new_offer_data = dict(offer_data)
    new_offer_data.update({"cabin": new_cabin, "raw": new_raw})
    offer_enc_new = _encrypt_secret(
        json.dumps(new_offer_data, ensure_ascii=False))
    summary_json = json.dumps(new_summary, ensure_ascii=False)
    price_changed = (bool(verify.get("price_changed"))
                     or abs(new_price - old_price) > PRICE_EPS)
    if price_changed:
        _db_update_prepared(booking_id, offer_enc_new, summary_json,
                            "", _now() + CONFIRM_TTL)
        logger.info("real confirm price changed chat=%r booking=%s "
                    "old=%s new=%s", chat_ref, booking_id, old_price,
                    new_price)
        return {
            "ok": True,
            "status": "prepared",
            "price_changed": True,
            "old_price": old_price,
            "new_price": new_price,
            "currency": new_currency,
            "summary": new_summary,
            "order_mode": ORDER_MODE,
            "instructions": (
                "价格发生变化：把原价和现价告诉用户，询问是否按新价格确认预订。"
                "只有用户明确确认后，才再次调用 ext_ticket_confirm_booking；"
                "调用时不需要传任何编号或凭证。不要自动连续确认，也不要直接"
                "回复“收到订票信息”。"
            ),
        }
    created_at = _now()
    try:
        order_info = _upstream_create_order(
            row, new_offer_data, new_summary,
            procurement_no=procurement_no)
    except AdapterError:
        raise
    except Exception as e:
        logger.exception("真实创单失败: %s", e)
        raise AdapterError("创建订单失败，请稍后再试", "ORDER_FAILED")
    order_no = str((order_info or {}).get("order_no") or procurement_no)
    if not order_no:
        raise AdapterError("创单接口未返回订单号，请联系管理员", "ORDER_FAILED")
    payment_ref = _new_payment_ref()
    payment_token_hash = hashlib.sha256(payment_ref.encode("utf-8")).hexdigest()
    qr_file = _make_mock_payment_qr(order_no, new_summary, payment_ref)
    try:
        _db_update_prepared(booking_id, offer_enc_new, summary_json,
                            "", _now() + PAYMENT_TTL)
        _db_update_order_state(booking_id, "awaiting_payment",
                               "订单已创建，待支付")
        _db_save_fulfillment(booking_id, chat_ref, order_no,
                             "awaiting_payment", qr_file, payment_ref,
                             payment_token_hash, created_at)
    except Exception as e:
        logger.exception("保存真实创单/支付状态失败: %s", e)
        raise AdapterError("保存订单支付信息失败，请稍后再试", "DB_ERROR")
    _db_clear_chat_detail(chat_ref)
    logger.info("real confirm create order chat=%r booking=%s proc=%s "
                "platform=%s price=%s qr=%s", chat_ref, booking_id,
                order_no, (order_info or {}).get("platform_order_no"),
                new_price, qr_file)
    fulfill = _db_get_fulfillment(booking_id)
    return _awaiting_payment_response(
        _db_get_order(booking_id) or row, fulfill, False)


def handle_confirm(body):
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    if _as_bool(body.get("chat_is_group")):
        raise AdapterError("订票只能在私聊中进行，请私聊小漓完成订票。",
                           "PRIVATE_ONLY")
    row = _db_get_latest_prepared(chat_ref)
    if not row:
        latest_order = _db_get_latest_order(chat_ref)
        fulfill = (_db_get_fulfillment(latest_order.get("booking_id"))
                   if latest_order else None)
        if fulfill:
            if fulfill.get("status") == "awaiting_payment":
                fulfill = _refresh_payment_qr(latest_order, fulfill)
                return _awaiting_payment_response(latest_order, fulfill, True)
            if fulfill.get("status") == "paid":
                # 页面已确认但还没出票（例如页面先确认、等待链路超时后又点
                # 了确认）：这次确认直接补出票，不能返回空票号。
                return handle_confirm_payment(
                    {"chat_ref": chat_ref, "chat_is_group": False})
            if fulfill.get("status") == "ticketed":
                return _ticketed_response(latest_order, fulfill, True)
        # 兼容旧 v0.3 已返回“收到订票信息”的订单：用户再次确认时把它重新
        # 打开为 prepared，继续走新流程（重新验价 → 创单 → 支付二维码）。
        # 仅限最近 24 小时，避免很久以前的测试/历史订单被意外重启。
        if (latest_order
                and str(latest_order.get("status") or "") in ("recorded", "submitted")
                and _now() - float(latest_order.get("created_at") or 0) <= 86400
                and latest_order.get("offer_enc")):
            try:
                _db_update_prepared(latest_order.get("booking_id"),
                                    latest_order.get("offer_enc"),
                                    latest_order.get("summary_json"), "",
                                    _now() + CONFIRM_TTL)
                row = dict(latest_order)
                row["status"] = "prepared"
                row["expires_at"] = _now() + CONFIRM_TTL
                logger.info("reopen legacy recorded order chat=%r booking=%s",
                            chat_ref, latest_order.get("booking_id"))
            except Exception as e:
                logger.warning("重开旧已记录订单失败: %s", e)
        if row is None:
            raise AdapterError(
                "没有待确认的订单，请先选择航班/舱位并核对乘机人信息。",
                "NO_PENDING_ORDER")
    if float(row.get("expires_at") or 0) <= _now():
        _db_set_status(row.get("booking_id"), "expired", "确认已过期")
        _db_clear_chat_detail(chat_ref)
        raise AdapterError("预订确认已过期，请重新选择航班并提交乘机人信息。",
                           "CONFIRM_EXPIRED")
    if str(row.get("status") or "") != "prepared":
        raise AdapterError("订单状态异常，请重新准备订单。", "BAD_ORDER_STATUS")

    if ORDER_MODE == "real":
        return _handle_confirm_real(chat_ref, row)

    # ---- 提交前重新验价（测试方：回复预订时再验价一次） ----
    offer_data = _decrypt_offer(row.get("offer_enc") or "")
    query = offer_data.get("query") or {}
    old_raw = offer_data.get("raw") or {}
    old_cabin = offer_data.get("cabin") or {}
    old_price = _to_float(old_cabin.get("price"))
    if old_price is None:
        old_price = _offer_price(old_raw)
    if old_price is None:
        raise AdapterError("原订单价格数据缺失，请重新准备订单。",
                           "OFFER_UNREADABLE")
    upstream = _upstream_search(query.get("from_code") or "",
                                query.get("to_code") or "",
                                query.get("date") or "")
    policies, _total = _policies_from_upstream(upstream)
    new_raw, score = _pick_matching_offer(policies, old_raw)
    if not new_raw or score < 60:
        _db_set_status(row.get("booking_id"), "unavailable",
                       "该航班/舱位当前不可售")
        _db_clear_chat_detail(chat_ref)
        logger.info("confirm unavailable chat=%r booking=%s flight=%s cabin=%s",
                    chat_ref, row.get("booking_id"),
                    old_cabin.get("flight_no"), old_cabin.get("booking_class"))
        raise AdapterError(
            "该航班或舱位已经售罄/下架，请重新查票并选择其他航班。",
            "OFFER_UNAVAILABLE")
    new_price = _offer_price(new_raw)
    if new_price is None:
        _db_set_status(row.get("booking_id"), "unavailable",
                       "该航班/舱位当前不可售")
        _db_clear_chat_detail(chat_ref)
        raise AdapterError("该航班/舱位当前不可售，请重新查票。",
                           "OFFER_UNAVAILABLE")
    new_res = _normalize_policy(new_raw)
    new_norm = new_res[0] if new_res else {}
    if not new_norm:
        _db_set_status(row.get("booking_id"), "unavailable",
                       "该航班/舱位当前不可售")
        _db_clear_chat_detail(chat_ref)
        raise AdapterError("该航班/舱位当前不可售，请重新查票。",
                           "OFFER_UNAVAILABLE")

    # 更新存储中的 offer 快照（即使价格不变，也用最新的 offerToken）
    flight_summary = dict(offer_data.get("flight") or {})
    for k in ("flight_no", "carrier", "dep_airport", "dep_airport_name",
              "arr_airport", "arr_airport_name", "dep_terminal",
              "arr_terminal", "dep_time", "arr_time", "dep_hhmm", "arr_hhmm",
              "stops", "segments_count", "stops_label", "via"):
        if k in new_norm:
            flight_summary[k] = new_norm[k]
    new_summary = dict(json.loads(row.get("summary_json") or "{}"))
    for k in ("flight_no", "dep_time", "arr_time", "dep_airport_name",
              "arr_airport_name", "dep_terminal", "arr_terminal",
              "stops_label", "cabin_class", "booking_class", "product",
              "supplier", "price", "currency", "remaining_seats"):
        if k in new_norm:
            new_summary[k] = new_norm[k]
    offer_data.update({
        "flight": flight_summary,
        "cabin": new_norm,
        "raw": new_raw,
    })
    offer_enc_new = _encrypt_secret(
        json.dumps(offer_data, ensure_ascii=False))
    summary_json = json.dumps(new_summary, ensure_ascii=False)

    price_changed = abs(new_price - old_price) > PRICE_EPS
    if price_changed:
        _db_update_prepared(row.get("booking_id"), offer_enc_new, summary_json,
                            "", _now() + CONFIRM_TTL)
        logger.info("confirm price changed chat=%r booking=%s old=%s new=%s",
                    chat_ref, row.get("booking_id"), old_price, new_price)
        return {
            "ok": True,
            "status": "prepared",
            "price_changed": True,
            "old_price": old_price,
            "new_price": new_price,
            "currency": new_norm.get("currency") or "CNY",
            "summary": new_summary,
            "order_mode": ORDER_MODE,
            "instructions": (
                "价格发生变化：把原价和现价告诉用户，询问是否按新价格确认预订。"
                "只有用户明确确认后，才再次调用 ext_ticket_confirm_booking；"
                "调用时不需要传任何编号或凭证。不要自动连续确认，也不要直接回复"
                "“收到订票信息”。"
            ),
        }

    # 价格一致：验价通过 → 创单 → 生成模拟支付二维码
    created_at = _now()
    try:
        order_info = _upstream_create_order(row, offer_data, new_summary)
    except AdapterError:
        raise
    except Exception as e:
        logger.exception("创单失败: %s", e)
        raise AdapterError("创建订单失败，请稍后再试", "ORDER_FAILED")
    order_no = str((order_info or {}).get("order_no") or "")
    if not order_no:
        raise AdapterError("创单接口未返回订单号，请联系管理员", "ORDER_FAILED")
    payment_ref = _new_payment_ref()
    payment_token_hash = hashlib.sha256(payment_ref.encode("utf-8")).hexdigest()
    qr_file = _make_mock_payment_qr(order_no, new_summary, payment_ref)
    try:
        _db_update_prepared(row.get("booking_id"), offer_enc_new, summary_json,
                            "", _now() + PAYMENT_TTL)
        _db_update_order_state(row.get("booking_id"), "awaiting_payment",
                               "订单已创建，待支付")
        _db_save_fulfillment(row.get("booking_id"), chat_ref, order_no,
                             "awaiting_payment", qr_file, payment_ref,
                             payment_token_hash, created_at)
    except Exception as e:
        logger.exception("保存创单/支付状态失败: %s", e)
        raise AdapterError("保存订单支付信息失败，请稍后再试", "DB_ERROR")
    _db_clear_chat_detail(chat_ref)
    logger.info("confirm create order chat=%r booking=%s order=%s price=%s "
                "qr=%s (mock payment)", chat_ref, row.get("booking_id"),
                order_no, new_price, qr_file)
    fulfill = _db_get_fulfillment(row.get("booking_id"))
    return _awaiting_payment_response(
        _db_get_order(row.get("booking_id")) or row, fulfill, False)


def handle_confirm_payment(body):
    """用户扫码后回复已支付 → 模拟支付成功 → 出票 → 查单。"""
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    if _as_bool(body.get("chat_is_group")):
        raise AdapterError("订票只能在私聊中进行，请私聊小漓完成订票。",
                           "PRIVATE_ONLY")
    order = _db_get_latest_order(chat_ref)
    if not order:
        raise AdapterError("没有找到订单，请先选择航班并确认预订。",
                           "NO_ORDER")
    booking_id = order.get("booking_id")
    fulfill = _db_get_fulfillment(booking_id)
    if not fulfill:
        if str(order.get("status") or "") == "prepared":
            raise AdapterError(
                "还没有支付二维码。请先回复『预订』确认订单并扫码，再回复『已支付』。",
                "NO_PAYMENT")
        raise AdapterError("没有可支付的订单，请先确认预订。", "NO_PAYMENT")
    fstatus = str(fulfill.get("status") or "")
    if fstatus == "ticketed":
        resp = _ticketed_response(order, fulfill, True)
        resp["query"] = _model_query_view(order, fulfill)
        return resp
    if fstatus not in ("awaiting_payment", "paid"):
        raise AdapterError("当前订单已失效，请重新查票。", "ORDER_EXPIRED")
    now = _now()
    order_no = str(fulfill.get("order_no") or "")
    summary = _load_summary(order)
    if ORDER_MODE == "real":
        return _real_complete_payment(chat_ref, order, fulfill, summary)
    if fstatus == "awaiting_payment":
        _db_update_fulfillment(booking_id, status="paid", paid_at=now)
        logger.info("mock payment confirmed chat=%r booking=%s order=%s "
                    "amount=%s", chat_ref, booking_id, order_no,
                    summary.get("price"))
    try:
        ticket = _upstream_issue_ticket(order_no, booking_id, summary)
    except AdapterError:
        raise
    except Exception as e:
        logger.exception("出票失败: %s", e)
        raise AdapterError("出票失败，请稍后再试", "TICKET_FAILED")
    if not isinstance(ticket, dict) or not ticket.get("ticket_no"):
        raise AdapterError("出票接口未返回票号，请联系管理员", "TICKET_FAILED")
    _db_update_fulfillment(
        booking_id, status="ticketed", ticketed_at=now,
        ticket_no=str(ticket.get("ticket_no") or ""),
        ticket_json=json.dumps(ticket, ensure_ascii=False))
    _db_update_order_state(booking_id, "ticketed", "已出票", confirmed_at=now)
    query = {}
    try:
        query = _upstream_query_order(order_no, booking_id)
    except AdapterError as e:
        query = {"error": e.message, "code": e.code}
    except Exception as e:
        logger.warning("出票后查单失败: %s", e)
        query = {"error": "查单暂时不可用"}
    if query:
        _db_update_fulfillment(
            booking_id, query_json=json.dumps(query, ensure_ascii=False))
    fulfill = _db_get_fulfillment(booking_id) or fulfill
    order = _db_get_order(booking_id) or order
    resp = _ticketed_response(order, fulfill, False)
    resp["query"] = query
    logger.info("confirm_payment ticketed chat=%r booking=%s order=%s "
                "ticket=%s", chat_ref, booking_id, order_no,
                ticket.get("ticket_no"))
    return resp


def handle_order_status(body):
    """查单：返回当前会话最近一张订单的支付/出票状态。"""
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    if _as_bool(body.get("chat_is_group")):
        raise AdapterError("订单查询只能在私聊中进行，请私聊小漓。",
                           "PRIVATE_ONLY")
    order = _db_get_latest_order(chat_ref)
    if not order:
        raise AdapterError("还没有订单，请先选择航班并确认预订。", "NO_ORDER")
    booking_id = order.get("booking_id")
    fulfill = _db_get_fulfillment(booking_id)
    summary = _load_summary(order)
    # real 模式的查单：以聚合 /order/query 为准，并回写本地 ticket/状态。
    if (ORDER_MODE == "real" and fulfill
            and str(fulfill.get("status") or "") == "paid"
            and str(fulfill.get("order_no") or "")):
        try:
            qdata = _upstream_query_order(str(fulfill.get("order_no") or ""),
                                          booking_id)
        except AdapterError as e:
            logger.warning("real order status query failed: %s", e)
            qdata = None
        if qdata is not None:
            q_ticket, q_status, q_failed = _real_query_ticket(
                qdata, str(fulfill.get("order_no") or ""), summary)
            if q_ticket:
                _db_update_fulfillment(
                    booking_id, status="ticketed", ticketed_at=_now(),
                    ticket_no=str(q_ticket.get("ticket_no") or ""),
                    ticket_json=json.dumps(q_ticket, ensure_ascii=False),
                    query_json=json.dumps(qdata, ensure_ascii=False))
                _db_update_order_state(booking_id, "ticketed", "已出票",
                                       confirmed_at=_now())
                logger.info("real order status synced ticketed booking=%s "
                            "order=%s ticket=%s", booking_id,
                            fulfill.get("order_no"), q_ticket.get("ticket_no"))
            elif q_failed:
                _db_update_fulfillment(
                    booking_id, status="failed",
                    query_json=json.dumps(qdata, ensure_ascii=False))
                _db_update_order_state(booking_id, "failed",
                                       f"出票失败({q_status})")
                logger.warning("real order status failed booking=%s "
                               "order=%s status=%s", booking_id,
                               fulfill.get("order_no"), q_status)
            else:
                _db_update_fulfillment(
                    booking_id, query_json=json.dumps(qdata, ensure_ascii=False))
                _db_update_order_state(booking_id, "processing", "出票处理中")
            fulfill = _db_get_fulfillment(booking_id) or fulfill
            order = _db_get_order(booking_id) or order
            summary = _load_summary(order)
    status = str(order.get("status") or (fulfill or {}).get("status") or "")
    resp = {
        "ok": True,
        "status": status,
        "order_no": (fulfill or {}).get("order_no") or "",
        "price_changed": False,
        "revalidated": True,
        "summary": summary,
        "payment_status": (fulfill or {}).get("status") or "not_created",
        "order_mode": ORDER_MODE,
    }
    if fulfill:
        if fulfill.get("status") == "ticketed":
            resp["ticket"] = _ticket_payload(fulfill, summary)
        if fulfill.get("status") == "awaiting_payment":
            resp["payment"] = _payment_payload(fulfill, summary)
        if fulfill.get("query_json"):
            resp["query"] = _model_query_view(order, fulfill, summary)
    if status == "awaiting_payment":
        resp["instructions"] = (
            "告诉用户订单已创建、正在等支付，请扫描此前发出的支付二维码并在"
            "页面按提示确认支付；如果页面打不开，可回复『已支付』兜底。"
            "如果用户已经找不到二维码，可以提示他回复『重新发二维码』；"
            "你可调用 ext_ticket_confirm_booking（幂等）重发。"
        )
    elif status == "ticketed":
        resp["instructions"] = _instructions_ticket(resp.get("ticket") or {})
    elif status == "prepared":
        resp["instructions"] = "用户还没完成预订确认；请先让用户核对订单并回复『预订』。"
    elif status in ("recorded", "submitted"):
        resp["instructions"] = (
            "这是旧版本已记录、但还没有支付二维码的订单。请调用 "
            "ext_ticket_confirm_booking（无参数）重新打开并生成/重发支付二维码；"
            "不要重新查票或重新 prepare。最多可重开 24 小时内的旧订单。"
        )
    elif status == "processing":
        resp["instructions"] = (
            "支付已确认，聚合接口正在出票。请让用户稍后发『查单』，不要重新扫码、"
            "重新预订或更换订单号；只有返回票号后才能说已出票。"
        )
    elif status == "failed":
        resp["instructions"] = (
            "聚合接口出票失败。如实告诉用户订单未出票，提供 query 中的状态信息；"
            "不要声称已出票，不要更换订单号重新下单。"
        )
    elif status == "paid":
        resp["instructions"] = "支付已确认但还没出票，请让用户回复『已支付』重试出票。"
    else:
        resp["instructions"] = "把订单当前状态如实告诉用户；需要时重新查票。"
    return resp


def handle_await_payment(body):
    """长轮询：等用户在模拟支付页点确认；确认后自动出票/查单。

    页面确认只负责把订单标为 paid；这里等到 paid 后复用 confirm_payment
    的出票/查单逻辑。超时不报错，返回 awaiting_payment，模型/小漓再提示
    用户继续扫码或直接回复“已支付”。
    """
    chat_ref = _req_str(body, "chat_ref", "会话标识", 200)
    if _as_bool(body.get("chat_is_group")):
        raise AdapterError("订票只能在私聊中进行，请私聊小漓完成订票。",
                           "PRIVATE_ONLY")
    try:
        limit = float(body.get("timeout_seconds") or PAYMENT_WAIT_SECONDS)
    except (TypeError, ValueError):
        limit = PAYMENT_WAIT_SECONDS
    limit = max(1.0, min(limit, 300.0))
    deadline = time.time() + limit
    while True:
        fulfill = _db_get_latest_fulfillment(chat_ref)
        if not fulfill:
            raise AdapterError("没有可等待支付的订单，请先确认预订。",
                               "NO_PAYMENT")
        status = str(fulfill.get("status") or "")
        order = _db_get_order(fulfill.get("booking_id"))
        if status == "ticketed":
            resp = _ticketed_response(order, fulfill, True)
            resp.update({"paid": True, "timed_out": False})
            return resp
        if status == "paid":
            resp = handle_confirm_payment({"chat_ref": chat_ref,
                                           "chat_is_group": False})
            resp.update({"paid": True, "timed_out": False})
            return resp
        if status != "awaiting_payment":
            raise AdapterError("订单状态异常，无法继续支付。", "BAD_ORDER_STATUS")
        if time.time() >= deadline:
            resp = _awaiting_payment_response(order, fulfill, True)
            resp.update({"paid": False, "timed_out": True})
            resp["instructions"] = (
                "超时还没收到支付确认。请让用户用微信扫描支付二维码，在打开的"
                "页面点击“确认支付（模拟）”；确认后小漓会自动继续出票。若页面"
                "打不开或需要手工确认，用户可以直接回复「已支付」。"
            )
            return resp
        time.sleep(0.4)


def handle_get_order(booking_id, query_string):
    chat_ref = ""
    try:
        qs = parse_qs(query_string or "")
        chat_ref = (qs.get("chat_ref") or [""])[0].strip()
    except Exception:
        chat_ref = ""
    row = _db_get_order(booking_id)
    if not row:
        raise AdapterError("订单不存在", "NOT_FOUND")
    if chat_ref and str(row.get("chat_ref") or "") != chat_ref:
        raise AdapterError("订单不属于该会话", "FORBIDDEN")
    return {"ok": True, "order": _public_order(row)}


# ----------------------------------------------------------------------
# HTTP
# ----------------------------------------------------------------------

_PAY_CSS = """
*{box-sizing:border-box}body{margin:0;background:#eef3f8;color:#17202a;
font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",sans-serif}
.wrap{max-width:460px;margin:24px auto;padding:0 16px}
.card{background:#fff;border-radius:18px;padding:22px 20px;box-shadow:0 10px 30px
rgba(20,40,80,.10)}
.brand{font-size:14px;color:#5b6b7f;letter-spacing:1px;margin-bottom:4px}
h1{font-size:22px;margin:2px 0 14px}.amount{font-size:34px;font-weight:700;
color:#0f6b4d;margin:8px 0 18px}.row{display:flex;justify-content:space-between;
gap:14px;padding:9px 0;border-bottom:1px solid #eef1f5;font-size:14px}
.row span:first-child{color:#7b8796}.row span:last-child{text-align:right}
.btn{display:block;width:100%;margin-top:20px;border:0;border-radius:12px;padding:15px;
background:#1f8f67;color:#fff;font-size:17px;font-weight:600;cursor:pointer}
.btn:active{background:#187453}.ok{background:#edf9f2;border:1px solid #bfe6d4;
border-radius:12px;padding:14px;margin-top:16px;color:#0f6b4d;line-height:1.6}
.note{font-size:13px;color:#7b8796;line-height:1.6;margin-top:16px}
.small{font-size:12px;color:#9aa7b5;text-align:center;margin-top:18px}
"""


def _pay_page_html(title, inner):
    footer = ("小漓机票 · 测试方（本地模拟），不会真实扣款"
              if ORDER_MODE == "stub" else
              "小漓机票 · 聚合接口模式，确认后将提交支付/出票")
    return ("<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">"
            "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">"
            f"<title>{html.escape(title)}</title><style>{_PAY_CSS}</style></head>"
            f"<body><div class=\"wrap\"><div class=\"card\">{inner}</div>"
            f"<div class=\"small\">{footer}</div>"
            "</div></body></html>")


def _pay_status_page(fulfill, order, summary, message="", http_title=None):
    if http_title is None:
        http_title = "支付确认" if ORDER_MODE == "real" else "模拟支付"
    is_real = ORDER_MODE == "real"
    btn_label = "确认支付" if is_real else "确认支付（模拟）"
    status = str((fulfill or {}).get("status") or "")
    ref = str((fulfill or {}).get("payment_ref") or "")
    order_no = str((fulfill or {}).get("order_no") or "")
    price = summary.get("price")
    try:
        price_s = f"¥{float(price):.2f}"
    except (TypeError, ValueError):
        price_s = ""
    ticket_no = str((fulfill or {}).get("ticket_no") or "")
    flight = summary.get("flight_no") or ""
    date_label = summary.get("date_label") or summary.get("date") or ""
    route = summary.get("route_label") or ""
    passenger = summary.get("passenger_name") or ""
    rows = "".join([
        f"<div class=\"row\"><span>订单号</span><span>{html.escape(order_no)}</span></div>",
        f"<div class=\"row\"><span>航班</span><span>{html.escape(flight)} "
        f"{html.escape(date_label)}</span></div>",
        f"<div class=\"row\"><span>航线</span><span>{html.escape(route)}</span></div>",
        f"<div class=\"row\"><span>乘机人</span><span>{html.escape(passenger)}</span></div>",
    ])
    if status == "awaiting_payment":
        inner = (
            "<div class=\"brand\">XIAOLI TICKET</div><h1>确认支付</h1>"
            f"<div class=\"amount\">{html.escape(price_s)}</div>{rows}"
            "<div class=\"note\">请核对订单信息。"
            + ("点击按钮后系统会调用聚合接口提交支付确认并出票；页面本身不扣款，"
               "结果以微信小漓回复为准。" if is_real else
               "点击下方按钮即视为模拟支付成功，小漓会自动继续出票并查单。")
            + "</div>"
            f"<form method=\"post\" action=\"/pay/{html.escape(ref, quote=True)}/confirm\">"
            f"<button class=\"btn\" type=\"submit\">{html.escape(btn_label)}</button></form>"
        )
    elif status == "paid":
        inner = (
            "<div class=\"brand\">XIAOLI TICKET</div><h1>支付已确认</h1>"
            f"<div class=\"amount\">{html.escape(price_s)}</div>{rows}"
            "<div class=\"ok\">"
            + ("支付确认成功。" if is_real else "模拟支付成功。")
            + "小漓正在继续出票；请回到微信查看"
            "电子票。若一分钟内没有收到，请在微信发「已支付」或「查单」。</div>"
        )
    elif status == "ticketed":
        inner = (
            "<div class=\"brand\">XIAOLI TICKET</div><h1>已支付并出票</h1>"
            f"<div class=\"row\"><span>票号</span><span>{html.escape(ticket_no)}</span></div>"
            f"{rows}<div class=\"ok\">这张订单已出票，请回到微信查看电子票。"
            "可发「查单」再次查询。</div>"
        )
    else:
        inner = (
            "<div class=\"brand\">XIAOLI TICKET</div><h1>订单状态</h1>"
            f"{rows}<div class=\"note\">当前状态：{html.escape(status or '未知')}"
            "。请回到微信查询订单或重新查票。</div>"
        )
    if message:
        inner = f"<div class=\"ok\">{html.escape(message)}</div>" + inner
    return _pay_page_html(http_title, inner)


class _PaymentHandler(BaseHTTPRequestHandler):
    server_version = "XiaoliMockPay/1.0"

    def log_message(self, fmt, *args):
        logger.debug("paypage " + fmt, *args)

    def _send(self, code, body, content_type="text/html; charset=utf-8"):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _parts(self):
        return [p for p in urlparse(self.path).path.split("/") if p]

    def do_GET(self):
        parts = self._parts()
        if len(parts) == 2 and parts[0] == "pay":
            ref = parts[1]
            fulfill = _db_get_fulfillment_by_ref(ref)
            if not fulfill:
                self._send(404, _pay_page_html(
                    "订单不存在",
                    "<h1>订单不存在</h1><div class=\"note\">支付链接无效或已过期。"
                    "请回到微信重新获取二维码。</div>"))
                return
            order = _db_get_order(fulfill.get("booking_id")) or {}
            summary = _load_summary(order)
            self._send(200, _pay_status_page(fulfill, order, summary))
            return
        self._send(404, _pay_page_html(
            "页面不存在", "<h1>页面不存在</h1><div class=\"note\">请从微信里的支付二维码进入。</div>"))

    def do_POST(self):
        parts = self._parts()
        if len(parts) == 3 and parts[0] == "pay" and parts[2] == "confirm":
            ref = parts[1]
            fulfill = _db_get_fulfillment_by_ref(ref)
            if not fulfill:
                self._send(404, _pay_page_html(
                    "订单不存在",
                    "<h1>订单不存在</h1><div class=\"note\">支付链接无效或已过期。"
                    "请回到微信重新获取二维码。</div>"))
                return
            if str(fulfill.get("status") or "") == "awaiting_payment":
                now = _now()
                try:
                    _db_update_fulfillment(
                        fulfill.get("booking_id"), status="paid", paid_at=now)
                    _db_update_order_state(
                        fulfill.get("booking_id"), "paid", "已支付，待出票")
                    logger.info("mock payment page confirmed booking=%s "
                                "order=%s", fulfill.get("booking_id"),
                                fulfill.get("order_no"))
                except Exception as e:
                    logger.exception("模拟支付页确认失败: %s", e)
                    self._send(500, _pay_page_html(
                        "确认失败",
                        "<h1>确认失败</h1><div class=\"note\">请回到微信重试，"
                        "或直接回复「已支付」。</div>"))
                    return
            fulfill = _db_get_fulfillment_by_ref(ref) or fulfill
            order = _db_get_order(fulfill.get("booking_id")) or {}
            summary = _load_summary(order)
            self._send(200, _pay_status_page(
                fulfill, order, summary, "模拟支付确认成功"))
            return
        self._send(404, _pay_page_html(
            "页面不存在", "<h1>页面不存在</h1><div class=\"note\">请从微信里的支付二维码进入。</div>"))


class _PayServer(ThreadingHTTPServer):
    allow_reuse_address = True
    daemon_threads = True


def _start_payment_page_server():
    """在局域网启动模拟支付页（只用于扫码确认，不是主适配 API）。"""
    if PAYMENT_MODE != "mock":
        return None
    try:
        srv = _PayServer(("0.0.0.0", PAYMENT_PAGE_PORT), _PaymentHandler)
    except OSError as e:
        logger.error("模拟支付页启动失败 port=%s: %s", PAYMENT_PAGE_PORT, e)
        return None
    threading.Thread(target=srv.serve_forever, name="mock-pay-page",
                     daemon=True).start()
    logger.info("模拟支付页已启动 %s", _payment_page_base())
    return srv


class _Handler(BaseHTTPRequestHandler):
    server_version = "XiaoliTicketAdapter/0.5"

    def log_message(self, fmt, *args):
        logger.debug("http " + fmt, *args)

    def _auth_ok(self):
        if not BOT_TOKEN:
            return False
        got = self.headers.get("Authorization") or ""
        return hmac.compare_digest(got, "Bearer " + BOT_TOKEN)

    def _send_json(self, status, obj):
        try:
            body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        except Exception:
            body = b'{"ok":false,"error":"serialization error"}'
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        try:
            self.wfile.write(body)
        except Exception:
            pass

    def _error(self, message, code="BAD_REQUEST"):
        self._send_json(200, {"ok": False, "error": message, "code": code})

    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == "/health":
            self._send_json(200, {
                "ok": True,
                "service": "xiaoli-ticket-adapter",
                "version": "0.5",
                "order_mode": ORDER_MODE,
                "payment_mode": PAYMENT_MODE,
                "payment_page_base": _payment_page_base() if PAYMENT_MODE == "mock" else "",
                "payment_page_port": PAYMENT_PAGE_PORT,
                "payment_wait_seconds": PAYMENT_WAIT_SECONDS,
                "search_channel_code": SEARCH_CHANNEL_CODE,
                "real_issue_wait_seconds": REAL_ISSUE_WAIT_SECONDS,
                "media_dir_configured": bool(MEDIA_DIR),
                "upstream_configured": bool(UPSTREAM_BASE and UPSTREAM_TOKEN),
                "bot_auth_configured": bool(BOT_TOKEN),
                "page_size": PAGE_SIZE,
                "max_cabins_per_flight": MAX_CABINS_PER_FLIGHT,
            })
            return
        if parsed.path.startswith("/v1/orders/"):
            if not self._auth_ok():
                self._send_json(401, {"ok": False, "error": "unauthorized",
                                      "code": "UNAUTHORIZED"})
                return
            booking_id = parsed.path[len("/v1/orders/"):].strip("/")
            try:
                result = handle_get_order(booking_id, parsed.query)
                self._send_json(200, result)
            except AdapterError as e:
                self._error(e.message, e.code)
            except Exception as e:
                logger.exception("GET order 失败: %s", e)
                self._send_json(500, {"ok": False,
                                      "error": "服务内部错误，请稍后再试",
                                      "code": "INTERNAL"})
            return
        self._send_json(404, {"ok": False, "error": "not found",
                              "code": "NOT_FOUND"})

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        if not self._auth_ok():
            self._send_json(401, {"ok": False, "error": "unauthorized",
                                  "code": "UNAUTHORIZED"})
            return
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length > 64 * 1024:
            self._error("请求体过大", "BODY_TOO_LARGE")
            return
        raw = self.rfile.read(length) if length else b"{}"
        try:
            body = json.loads(raw.decode("utf-8") or "{}")
        except Exception:
            self._error("请求体不是合法 JSON", "BAD_JSON")
            return
        if not isinstance(body, dict):
            self._error("请求体必须是 JSON 对象", "BAD_JSON")
            return
        try:
            if path == "/v1/quotes":
                self._send_json(200, handle_search(body))
            elif path == "/v1/quotes/next":
                self._send_json(200, handle_next(body))
            elif path == "/v1/quotes/filter":
                self._send_json(200, handle_filter(body))
            elif path == "/v1/quotes/back":
                self._send_json(200, handle_back(body))
            elif path == "/v1/flights/detail":
                self._send_json(200, handle_flight_detail(body))
            elif path == "/v1/orders/select_cabin":
                self._send_json(200, handle_select_cabin(body))
            elif path == "/v1/orders/prepare":
                self._send_json(200, handle_prepare(body))
            elif path == "/v1/orders/confirm":
                self._send_json(200, handle_confirm(body))
            elif path == "/v1/orders/confirm_payment":
                self._send_json(200, handle_confirm_payment(body))
            elif path == "/v1/orders/await_payment":
                self._send_json(200, handle_await_payment(body))
            elif path == "/v1/orders/status":
                self._send_json(200, handle_order_status(body))
            else:
                self._send_json(404, {"ok": False, "error": "not found",
                                      "code": "NOT_FOUND"})
        except AdapterError as e:
            logger.info("business error path=%s code=%s msg=%s",
                        path, e.code, e.message)
            self._error(e.message, e.code)
        except Exception as e:
            logger.error("POST %s 异常: %s\n%s", path, e, traceback.format_exc())
            self._send_json(500, {"ok": False,
                                  "error": "服务内部错误，请稍后再试",
                                  "code": "INTERNAL"})


class _Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def main():
    _init_db()
    logger.info("ticket adapter starting host=%s port=%s upstream=%s "
                "order_mode=%s payment_mode=%s payment_page=%s:%s "
                "upstream_configured=%s bot_auth_configured=%s "
                "page_size=%s max_cabins=%s",
                HOST, PORT, UPSTREAM_BASE or "-", ORDER_MODE, PAYMENT_MODE,
                PAYMENT_PAGE_PORT, PAYMENT_WAIT_SECONDS,
                bool(UPSTREAM_BASE and UPSTREAM_TOKEN), bool(BOT_TOKEN),
                PAGE_SIZE, MAX_CABINS_PER_FLIGHT)
    pay_server = _start_payment_page_server()
    if not BOT_TOKEN:
        logger.warning("BOT_TOKEN 未配置：所有 /v1 请求都会返回 401")
    if not UPSTREAM_TOKEN:
        logger.warning("UPSTREAM_TOKEN 未配置：查价会失败")
    server = _Server((HOST, PORT), _Handler)
    try:
        with open(os.path.join(BASE_DIR, "adapter.pid"), "w",
                  encoding="ascii") as f:
            f.write(str(os.getpid()))
    except OSError:
        pass
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        if pay_server is not None:
            try:
                pay_server.shutdown()
                pay_server.server_close()
            except Exception:
                pass
        try:
            os.remove(os.path.join(BASE_DIR, "adapter.pid"))
        except OSError:
            pass


if __name__ == "__main__":
    main()
