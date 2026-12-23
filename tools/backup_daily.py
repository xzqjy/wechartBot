# -*- coding: utf-8 -*-
"""小漓每日备份：订单记录 + 聊天记录 → C:\\chatBot\\YYYY-MM-DD\\

- 订单：SQLite 在线备份整个 orders.sqlite3；另导出“当日有活动”的订单 JSON/CSV。
- 聊天：完整复制 memory/chat_meta/memory_deep；另合并当日聊天消息为
  chat_today.json；bot.log/bot_run.log 也作为补充审计留存。
- 备份目录先在临时目录写完再替换，避免中途失败破坏旧备份。
- 只依赖 Python 标准库；可直接由 Windows 计划任务每天 22:00 调用。
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import shutil
import sqlite3
import sys
import time
import urllib.parse
from datetime import datetime
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
TICKET_DB = REPO / "ticket_adapter" / "data" / "orders.sqlite3"
XIAOLI_DIR = REPO / "xiaoli_desktop"
DEFAULT_DEST = Path(r"C:\chatBot")

CHAT_COPY_NAMES = (
    "memory.json",
    "memory_global.json",
    "chat_meta.json",
    "processed_ids.json",
    "memory.json.bak",
    "memory_global.json.bak",
)
LOG_COPY_NAMES = ("bot.log", "bot_run.log")


def _now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _fmt_ts(value):
    try:
        return datetime.fromtimestamp(float(value)).strftime("%Y-%m-%d %H:%M:%S")
    except (TypeError, ValueError, OSError, OverflowError):
        return ""


def _sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _copy_retry(src, dst, attempts=5):
    last = None
    for i in range(attempts):
        try:
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
            return True, ""
        except Exception as e:  # noqa: BLE001 - 备份失败要记录，不中断其他文件
            last = repr(e)
            time.sleep(0.4 * (i + 1))
    return False, str(last or "copy failed")


def _load_json_retry(path, attempts=5):
    last = None
    for i in range(attempts):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f), ""
        except Exception as e:  # noqa: BLE001
            last = repr(e)
            time.sleep(0.4 * (i + 1))
    return None, str(last or "json read failed")


def _append_log(dest, line):
    try:
        dest.mkdir(parents=True, exist_ok=True)
        with open(dest / "backup.log", "a", encoding="utf-8") as f:
            f.write(f"[{_now_text()}] {line}\n")
    except Exception:
        pass


def _write_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def _backup_orders(work_dir, day, warnings):
    out_dir = work_dir / "orders"
    out_dir.mkdir(parents=True, exist_ok=True)
    snapshot = out_dir / "orders.sqlite3"
    if not TICKET_DB.is_file():
        warnings.append(f"订单数据库不存在: {TICKET_DB}")
        return {"count": 0, "snapshot": False}

    try:
        src = sqlite3.connect(str(TICKET_DB), timeout=30)
        dst = sqlite3.connect(str(snapshot))
        try:
            src.backup(dst)
            check = dst.execute("PRAGMA integrity_check").fetchone()
            if not check or str(check[0]).lower() != "ok":
                warnings.append(f"订单备份完整性检查失败: {check!r}")
        finally:
            dst.close()
            src.close()
    except Exception as e:  # noqa: BLE001
        warnings.append(f"订单 SQLite 备份失败: {e!r}")
        return {"count": 0, "snapshot": False}

    records = []
    try:
        conn = sqlite3.connect(str(snapshot))
        conn.row_factory = sqlite3.Row
        rows = conn.execute(
            """
            SELECT o.booking_id, o.chat_ref, o.status AS order_status,
                   o.summary_json, o.reply,
                   o.created_at AS order_created_at, o.confirmed_at,
                   f.order_no, f.status AS fulfillment_status,
                   f.created_at AS payment_created_at, f.paid_at,
                   f.ticketed_at, f.ticket_no, f.ticket_json, f.query_json,
                   f.qr_file
            FROM orders o
            LEFT JOIN order_fulfillment f ON f.booking_id = o.booking_id
            ORDER BY o.created_at ASC
            """
        ).fetchall()
        for r in rows:
            ts_values = [
                r["order_created_at"], r["confirmed_at"],
                r["payment_created_at"], r["paid_at"], r["ticketed_at"],
            ]
            days = {_fmt_ts(v)[:10] for v in ts_values if _fmt_ts(v)}
            if day not in days:
                continue
            try:
                summary = json.loads(r["summary_json"] or "{}")
            except Exception:
                summary = {}
            try:
                ticket = json.loads(r["ticket_json"] or "{}")
            except Exception:
                ticket = {}
            try:
                query = json.loads(r["query_json"] or "{}")
            except Exception:
                query = {}
            ticket_no = (r["ticket_no"] or ticket.get("ticket_no") or "")
            records.append({
                "booking_id": r["booking_id"],
                "chat_ref": r["chat_ref"],
                "order_no": r["order_no"] or "",
                "order_status": r["order_status"],
                "payment_status": r["fulfillment_status"] or "",
                "summary": summary,
                "ticket": ticket,
                "ticket_no": ticket_no,
                "order_created_at": _fmt_ts(r["order_created_at"]),
                "confirmed_at": _fmt_ts(r["confirmed_at"]),
                "payment_created_at": _fmt_ts(r["payment_created_at"]),
                "paid_at": _fmt_ts(r["paid_at"]),
                "ticketed_at": _fmt_ts(r["ticketed_at"]),
                "reply": r["reply"] or "",
                "query": query,
            })
        conn.close()
    except Exception as e:  # noqa: BLE001
        warnings.append(f"读取当日订单失败: {e!r}")

    payload = {
        "date": day,
        "generated_at": _now_text(),
        "order_count": len(records),
        "orders": records,
    }
    _write_json(out_dir / "orders_today.json", payload)

    cols = [
        "order_no", "booking_id", "chat_ref", "order_status",
        "payment_status", "ticket_no", "flight_no", "date", "dep_time",
        "arr_time", "route_label", "passenger_name", "id_number_masked",
        "phone_masked", "cabin_class", "booking_class", "product", "price",
        "currency", "order_created_at", "confirmed_at", "paid_at",
        "ticketed_at", "reply",
    ]
    try:
        with open(out_dir / "orders_today.csv", "w", encoding="utf-8-sig",
                  newline="") as f:
            w = csv.DictWriter(f, fieldnames=cols)
            w.writeheader()
            for rec in records:
                s = rec.get("summary") or {}
                w.writerow({
                    "order_no": rec.get("order_no"),
                    "booking_id": rec.get("booking_id"),
                    "chat_ref": rec.get("chat_ref"),
                    "order_status": rec.get("order_status"),
                    "payment_status": rec.get("payment_status"),
                    "ticket_no": rec.get("ticket_no"),
                    "flight_no": s.get("flight_no"),
                    "date": s.get("date"),
                    "dep_time": s.get("dep_time"),
                    "arr_time": s.get("arr_time"),
                    "route_label": s.get("route_label"),
                    "passenger_name": s.get("passenger_name"),
                    "id_number_masked": s.get("id_number_masked"),
                    "phone_masked": s.get("phone_masked"),
                    "cabin_class": s.get("cabin_class"),
                    "booking_class": s.get("booking_class"),
                    "product": s.get("product"),
                    "price": s.get("price"),
                    "currency": s.get("currency"),
                    "order_created_at": rec.get("order_created_at"),
                    "confirmed_at": rec.get("confirmed_at"),
                    "paid_at": rec.get("paid_at"),
                    "ticketed_at": rec.get("ticketed_at"),
                    "reply": rec.get("reply"),
                })
    except Exception as e:  # noqa: BLE001
        warnings.append(f"写 orders_today.csv 失败: {e!r}")

    return {"count": len(records), "snapshot": True}


def _collect_chat_today(day, warnings):
    messages = []
    seen = set()
    chat_meta = {}
    meta_path = XIAOLI_DIR / "chat_meta.json"
    if meta_path.is_file():
        data, err = _load_json_retry(meta_path)
        if data is None:
            warnings.append(f"读取 chat_meta.json 失败: {err}")
        elif isinstance(data, dict):
            chat_meta = data

    def add(chat, role, content, when, source):
        if not isinstance(when, str) or not when.startswith(day):
            return
        if not isinstance(content, str):
            content = "" if content is None else str(content)
        key = (chat, role, when, content)
        if key in seen:
            return
        seen.add(key)
        info = chat_meta.get(chat) if isinstance(chat_meta.get(chat), dict) else {}
        messages.append({
            "chat": chat,
            "role": role,
            "time": when,
            "content": content,
            "source": source,
            "is_group": bool(info.get("is_group", False)),
        })

    memory_path = XIAOLI_DIR / "memory.json"
    memory, err = _load_json_retry(memory_path)
    if memory is None:
        warnings.append(f"读取 memory.json 失败: {err}")
    elif isinstance(memory, dict):
        for chat, value in memory.items():
            if not isinstance(value, dict):
                continue
            for msg in value.get("recent") or []:
                if isinstance(msg, dict):
                    add(str(chat), str(msg.get("role") or ""),
                        msg.get("content") or "", msg.get("time") or "",
                        "memory.json")

    deep_dir = XIAOLI_DIR / "memory_deep"
    if deep_dir.is_dir():
        for path in sorted(deep_dir.glob("*.jsonl")):
            chat = urllib.parse.unquote(path.stem)
            try:
                with open(path, "r", encoding="utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if not line:
                            continue
                        try:
                            msg = json.loads(line)
                        except Exception:
                            continue
                        if isinstance(msg, dict):
                            add(chat, str(msg.get("role") or ""),
                                msg.get("content") or "", msg.get("time") or "",
                                "memory_deep")
            except Exception as e:  # noqa: BLE001
                warnings.append(f"读取 deep memory {path.name} 失败: {e!r}")

    messages.sort(key=lambda m: m.get("time") or "")
    grouped = {}
    for m in messages:
        chat = m["chat"]
        item = grouped.setdefault(chat, {
            "is_group": m.get("is_group", False),
            "message_count": 0,
            "messages": [],
        })
        item["messages"].append({
            "time": m["time"], "role": m["role"],
            "content": m["content"], "source": m["source"],
        })
        item["message_count"] += 1
    return {
        "date": day,
        "generated_at": _now_text(),
        "message_count": len(messages),
        "chat_count": len(grouped),
        "chats": grouped,
    }


def _backup_chats(work_dir, day, warnings):
    out_dir = work_dir / "chats"
    out_dir.mkdir(parents=True, exist_ok=True)

    for name in CHAT_COPY_NAMES:
        src = XIAOLI_DIR / name
        if src.is_file():
            ok, err = _copy_retry(src, out_dir / name)
            if not ok:
                warnings.append(f"复制 {name} 失败: {err}")

    deep_src = XIAOLI_DIR / "memory_deep"
    deep_dst = out_dir / "memory_deep"
    if deep_src.is_dir():
        try:
            if deep_dst.exists():
                shutil.rmtree(deep_dst)
            shutil.copytree(deep_src, deep_dst)
        except Exception as e:  # noqa: BLE001
            warnings.append(f"复制 memory_deep 失败: {e!r}")

    logs_dir = work_dir / "logs"
    for name in LOG_COPY_NAMES:
        src = XIAOLI_DIR / name
        if src.is_file():
            ok, err = _copy_retry(src, logs_dir / name)
            if not ok:
                warnings.append(f"复制 {name} 失败: {err}")

    chat_today = _collect_chat_today(day, warnings)
    _write_json(out_dir / "chat_today.json", chat_today)
    return {
        "count": chat_today["message_count"],
        "chats": chat_today["chat_count"],
        "files": sorted(p.name for p in out_dir.iterdir()),
    }


def _manifest(work_dir, day, order_info, chat_info, warnings, started):
    files = []
    for path in sorted(work_dir.rglob("*")):
        if not path.is_file() or path.name == "manifest.json":
            continue
        try:
            files.append({
                "path": str(path.relative_to(work_dir)).replace("\\", "/"),
                "size": path.stat().st_size,
                "sha256": _sha256(path),
            })
        except Exception as e:  # noqa: BLE001
            warnings.append(f"计算校验失败 {path.name}: {e!r}")
    return {
        "date": day,
        "backup_at": _now_text(),
        "duration_seconds": round(time.time() - started, 2),
        "sources": {
            "orders_db": str(TICKET_DB),
            "chat_dir": str(XIAOLI_DIR),
        },
        "orders_today_count": order_info.get("count", 0),
        "chat_today_count": chat_info.get("count", 0),
        "chat_today_chat_count": chat_info.get("chats", 0),
        "files": files,
        "warnings": warnings,
    }


def _write_readme(dest):
    readme = dest / "README.txt"
    text = (
        "小漓每日备份目录\n"
        "================\n\n"
        "每天 22:00 运行，目录按备份日期命名：\n"
        "  YYYY-MM-DD\\orders\\orders.sqlite3      完整订单/会话状态数据库快照\n"
        "  YYYY-MM-DD\\orders\\orders_today.json  当日有活动的订单（含摘要/电子票）\n"
        "  YYYY-MM-DD\\orders\\orders_today.csv   当日订单表格（UTF-8 BOM，可用 Excel 打开）\n"
        "  YYYY-MM-DD\\chats\\memory.json          完整会话记忆\n"
        "  YYYY-MM-DD\\chats\\memory_deep\\        完整深层聊天记录（JSONL）\n"
        "  YYYY-MM-DD\\chats\\chat_today.json      合并后的当日聊天消息\n"
        "  YYYY-MM-DD\\logs\\bot*.log              当日运行日志（补充审计）\n"
        "  YYYY-MM-DD\\manifest.json              文件清单、校验和、当日本数统计\n"
        "  backup.log                             每次备份的运行记录\n\n"
        "保留策略：脚本不会自动删除历史日期目录；需要清理请手动删除旧目录。\n\n"
        "注意：聊天记录可能包含用户发送的敏感信息（证件、手机号、密钥、截图文字等），\n"
        "订单也含乘机人信息；请勿把 C:\\chatBot 放到共享/网盘/代码仓库，或至少要加密。\n"
        "orders.sqlite3 的 passenger_enc/offer_enc 绑定当前 Windows 用户和机器，\n"
        "换机后这些加密字段不一定能解密，但摘要、票号、金额、状态仍可读。\n"
    )
    try:
        dest.mkdir(parents=True, exist_ok=True)
        readme.write_text(text, encoding="utf-8")
    except Exception:
        pass


def main():
    ap = argparse.ArgumentParser(description="小漓每日订单/聊天记录备份")
    ap.add_argument("--destination", default=str(DEFAULT_DEST))
    ap.add_argument("--date", default=datetime.now().strftime("%Y-%m-%d"),
                    help="备份日期和当日筛选日期，默认今天")
    args = ap.parse_args()
    day = args.date
    dest = Path(args.destination)
    started = time.time()
    warnings = []
    work_dir = dest / f".{day}.tmp-{os.getpid()}"
    final_dir = dest / day
    try:
        dest.mkdir(parents=True, exist_ok=True)
        if work_dir.exists():
            shutil.rmtree(work_dir)
        work_dir.mkdir(parents=True)
        order_info = _backup_orders(work_dir, day, warnings)
        chat_info = _backup_chats(work_dir, day, warnings)
        manifest = _manifest(work_dir, day, order_info, chat_info, warnings, started)
        _write_json(work_dir / "manifest.json", manifest)

        old_dir = dest / f".{day}.old-{os.getpid()}"
        if old_dir.exists():
            shutil.rmtree(old_dir)
        if final_dir.exists():
            final_dir.rename(old_dir)
        try:
            work_dir.rename(final_dir)
        except Exception:
            if old_dir.exists() and not final_dir.exists():
                old_dir.rename(final_dir)
            raise
        if old_dir.exists():
            shutil.rmtree(old_dir)
        _write_readme(dest)
        msg = (f"backup ok date={day} orders_today={order_info.get('count', 0)} "
               f"chat_today={chat_info.get('count', 0)} "
               f"warnings={len(warnings)}")
        _append_log(dest, msg + (f" warnings={warnings!r}" if warnings else ""))
        print(msg)
        for w in warnings:
            print("WARNING:", w)
        return 0
    except Exception as e:  # noqa: BLE001
        _append_log(dest, f"backup FAILED date={day}: {e!r}")
        print(f"backup FAILED date={day}: {e!r}", file=sys.stderr)
        try:
            if work_dir.exists():
                shutil.rmtree(work_dir)
        except Exception:
            pass
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
