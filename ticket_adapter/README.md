# 小漓 · 机票订票适配服务（v0.5，测试方 + 真实聚合接口）

模型只通过小漓的 `ext_tools` 调用本服务；上游查价接口、Bearer token、原始
`offerId/offerToken` 都留在本服务内。

v0.4 在 v0.3 的“按会话保存查票/舱位状态”基础上，补齐标准订票的后半段：

**查价 → 验价 → 创单 → 支付 → 出票 → 查单**

- 创单：`order_mode=stub` 时生成本地订单号和订单状态；`order_mode=real` 时调用
  聚合开放接口 `/aggregation/order/create`。
- 支付：服务端生成可扫码的**局域网支付确认页 URL** 二维码，系统自动发给用户；
  用户扫码核对并按页面提示点击确认后，小漓会自动等待、出票、查单。
  - 测试方 `stub`：页面确认只是本地模拟，不真实扣款；
  - 聚合接口 `real`：页面确认后调用 `/order/pay` → `/order/issue` → `/order/query`。
- 出票：`stub` 生成模拟电子票号；`real` 以 `/order/query` 的 `status=ISSUED`
  且 `tickets[].ticketNo` 非空为准。
- 查单：`stub` 读本地状态；`real` 调用 `/order/query` 并同步回来；同时提供
  `ext_ticket_order_status` 工具供用户问单。

## 两种后端模式

| `order_mode` | 含义 | 验价 | 创单/支付/出票/查单 |
|---|---|---|---|
| `stub` | **测试方**（默认） | 重查报价并匹配 | 本地模拟，不真实下单/扣款/出票 |
| `real` | **真实聚合接口** | `/aggregation/quote/verify` | `/order/create` → `/order/pay` → `/order/issue` → `/order/query` |

切换方式：修改 `config.json` 的 `order_mode` 为 `stub` 或 `real`，然后重启适配服务。
两种模式的查价都走真实的 `/aggregation/quote/search`；`real` 模式的支付确认页
只是用户确认入口，真正调用聚合支付确认的是服务端。

真实聚合接口支持异步出票：`/order/issue` 后 `/order/query` 可能先返回
`PROCESSING`。这时适配服务返回 `status=processing`，让用户稍后查单；
`ext_ticket_order_status` 会实时查询并回写票号。出票失败/取消会返回
`status=failed`，不会伪造票号。

`search_channel_code` 可选（默认空=全部已授权渠道）：填
`HANG_BAN_GUAN_JIA_FEN_XIAO` 等可只查某个渠道，降低国内首屏耗时；只用于
测试或特定渠道查询时使用。真实模式实测应选择可售报价，验价失败时重新查票。



## 文件

| 文件 | 说明 |
|---|---|
| `adapter.py` | HTTP 服务：查票、选舱、创单、模拟支付二维码、模拟支付确认、出票、查单 |
| `cities.json` | 城市/机场名 → IATA 代码映射；机场名用于展示 |
| `config.json` | 运行时配置；上游 token / bot token 为 DPAPI 密文（**不要提交**） |
| `data/orders.sqlite3` | 订单、会话查票/舱位状态、创单/支付/出票结果 |
| `adapter.log` | 轮转日志（不记录完整证件号/手机号/token） |
| `start_adapter.cmd` | Windows 下双击启动适配服务 |
| `../xiaoli_desktop/wxauto/tickets/` | 模拟支付二维码 PNG；`media_dir` 下由适配服务生成 |

## 启动

```bat
cd repo\ticket_adapter
start_adapter.cmd
```

`start_adapter.cmd` 优先使用 `C:\python314\python.exe`（该解释器已有本机 Python
入站防火墙规则），没有时回退项目 venv。模拟支付页要从手机访问，本机适配服务
不能再只让 venv 解释器跑页面：如果手机打不开 `http://<局域网IP>:8791/pay/...`，
请确认手机和电脑在同一 Wi-Fi，并允许 Python/端口 8791 入站；不要只在本机
`127.0.0.1` 验证。

健康检查：

```powershell
Invoke-WebRequest http://127.0.0.1:8790/health -UseBasicParsing
```

服务监听 `http://127.0.0.1:8790`，仅回环地址可访问。支付二维码由小漓从
`media_dir`（和它配置的 `tasks_dir` 相同）读取并自动发送，不需要打开额外端口。

## 状态与时间

每个微信会话（`chat_ref`）在 SQLite 中保存：

- 最新查票路线/日期、当前时段、当前页；
- 最近选择的航班和舱位快照；
- 最新待确认/待支付/已出票订单。

| 配置 | 默认 | 含义 |
|---|---:|---|
| `search_ttl_seconds` | 900 秒 | 价格快照新鲜期；“看更多/看时段/换航班”超过后自动按原路线/日期/时段重查 |
| `search_context_ttl_seconds` | 172800 秒（48h） | 查票上下文保留期；超过需重新说路线/日期 |
| `detail_ttl_seconds` | 3600 秒 | 已选航班/舱位快照有效期 |
| `confirm_ttl_seconds` | 1800 秒 | 待确认订单有效期 |
| `payment_ttl_seconds` | 1800 秒 | 创单后的订单/支付阶段有效期 |

价格在用户最终回复「预订」时再次向上游验价；价格变化会先返回给用户确认，
不会静默按新价格提交。

## 接口（/v1 都要求 `Authorization: Bearer <bot_token>`）

`chat_ref`、`chat_is_group` 由小漓 `wechat_bot.py` 注入，模型传值会被覆盖。

### 查票、看更多、时段、换航班、选航班、选舱位

- `POST /v1/quotes`：首次查票
- `POST /v1/quotes/next`：看更多（沿用当前时段和下一页）
- `POST /v1/quotes/filter`：`time_slot` 上午/下午/晚上/凌晨/全天，回第 1 页
- `POST /v1/quotes/back`：换航班，回当前时段第 1 页
- `POST /v1/flights/detail`：`number`=当前页序号
- `POST /v1/orders/select_cabin`：`cabin_number`=舱位列表序号

详情与 v0.3 相同：模型响应不含 `search_id/flight_id/cabin_id/confirm_token`。

### POST /v1/orders/prepare

只接收乘机人姓名/身份证号/手机号，服务端使用已选舱位创建待确认订单。

### POST /v1/orders/confirm —— 验价 → 创单 → 支付确认二维码

请求只带 `chat_ref`/`chat_is_group`。价格一致后：

- `order_mode=stub`（测试方）：重查报价并匹配；生成内部订单号。
- `order_mode=real`（聚合接口）：先调 `/aggregation/quote/verify`；通过后调
  `/aggregation/order/create`。`procurementNo` 会在第一次确认时生成并写入
  `orders.procurement_no`，后续验价/创单重试复用同一单号。
- 两种模式都会在 `media_dir/tickets/` 生成支付确认二维码 PNG（`qrcode` 库），
  返回 `status=awaiting_payment`、`order_no`、`payment`（含 `qr_file` 相对路径、
  `amount`、`order_mode`）以及给模型的提示。
- 小漓侧 `wechat_bot.py` 识别到 `payment.qr_file` 后，**自动发送二维码图片和
  扫码提示**，并调用 `/v1/orders/await_payment` 长轮询等待手机页面确认；
  确认后按当前模式处理，用户不需要再发“已支付”。

二维码编码的是 `http://<本机局域网IP>:8791/pay/<payment_ref>`，不是纯文本。
本机页面确认接口会写 `status=paid`；`real` 模式下页面确认后调用真实
`/order/pay`、`/order/issue`，再通过 `/order/query` 取票号。
同一会话再次调用（未支付）会刷新为当前局域网地址的二维码；已出票返回电子票，幂等。

### POST /v1/orders/await_payment —— 等待页面确认（长轮询）

小漓在发出二维码后自动调用，`timeout_seconds` 默认 90 秒。页面确认后本接口
按模式处理：
- `stub`：本地模拟出票、查单；
- `real`：`/order/pay` → `/order/issue` → 轮询 `/order/query`；若渠道仍在
  `PROCESSING`，返回 `status=processing`，后续由查单接口同步票号。
超时返回 `paid=false`，由模型提示用户继续扫码或回复「已支付」。

### POST /v1/orders/confirm_payment —— 已支付 → 支付/出票/查单

请求只带会话标识；用户扫码后（页面打不开时）在聊天里回复「已支付」时由模型调用：

- `stub`：标记模拟已支付 → 本地模拟出票 → 本地查单；
- `real`：`/order/pay` → `/order/issue` → 轮询 `/order/query`；以
  `status=ISSUED` 且 `tickets[].ticketNo` 非空为真实出票成功。
返回 `status=ticketed`、`ticket`（票号、航班、乘机人等）和 `query` 摘要；
异步未出票时返回 `status=processing`。

重复调用幂等；群聊拒绝。**扫码本身不会通知适配服务**：页面确认是用户确认入口；
真实模式由服务端调用聚合支付确认，测试方仅本地模拟。页面打不开时可用「已支付」
作为兜底触发。

### POST /v1/orders/status —— 查单

请求只带会话标识；返回当前会话最新订单的支付/出票状态、电子票和/或待支付
二维码信息。群聊拒绝。`real` 模式下，订单处于 `paid` 时会实时调用
`/aggregation/order/query`，`ISSUED` 且有票号时回写本地并返回电子票；
`PROCESSING` 返回 `status=processing`；`FAILED/CANCELLED` 返回 `status=failed`。
用户问“查单/订单状态/出票了吗/二维码再发一下”时由模型调用。

### GET /v1/orders/&lt;booking_id&gt;?chat_ref=...

内部查询（脱敏），不暴露给模型。

## 小漓侧流程与工具

工具清单（`xiaoli_desktop/ext_tools/`）：

- `ticket_search`、`ticket_next`、`ticket_filter`、`ticket_back`
- `ticket_flight_detail`、`ticket_select_cabin`
- `ticket_prepare_booking`、`ticket_confirm_booking`
- `ticket_confirm_payment`、`ticket_order_status`

用户流程：

1. 搜票 → 选航班 → 选舱位 → 提供乘机人 → 核对摘要；
2. 用户回复「预订」→ `ticket_confirm_booking` → 系统自动发支付确认二维码；
3. 用户扫码并在页面确认 → 系统自动等待/出票；页面打不开时回复「已支付」兜底；
4. 用户问「查单/订单状态」→ `ticket_order_status`；真实模式异步出票时在此同步票号。

小漓侧有两个服务端防线：

- 同一轮 `prepare` 后不能直接 `confirm_booking`；`confirm_booking` 后不能同一轮
  直接 `confirm_payment`（必须先让用户扫码并回复「已支付」）。
- 价格变化后同一轮不能自动再次确认。

`wechat_bot.py` 新增支付二维码自动发送：解析 `ext_ticket_confirm_booking` 结果里
的 `payment.qr_file`，只允许发送 `tasks_dir` 内的 PNG；发送结果通过
`payment_qr_sent` 回填给模型。模型不会拿到/展示内部路径，也不依赖它调用
`send_file`。

## 配置

`config.json`（本机，**不要提交**）：

```json
{
  "host": "127.0.0.1",
  "port": 8790,
  "upstream_base": "http://47.111.8.74:8090/prod-api",
  "quote_path": "/openapi/v1/aggregation/quote/search",
  "upstream_token_enc": "dpapi:...",
  "bot_token_enc": "dpapi:...",
  "order_mode": "stub",
  "payment_mode": "mock",
  "search_channel_code": "",
  "media_dir": "E:\\AI\\DSH\\repo\\xiaoli_desktop\\wxauto",
  "search_ttl_seconds": 900,
  "search_context_ttl_seconds": 172800,
  "detail_ttl_seconds": 3600,
  "confirm_ttl_seconds": 1800,
  "payment_ttl_seconds": 1800,
  "page_size": 5,
  "max_cabins_per_flight": 8,
  "upstream_timeout_s": 30
}
```

- `media_dir` 应与小漓的 `tasks_dir` 指向同一目录；适配服务写
  `media_dir/tickets/pay_<order_no>.png`，小漓从同一目录读取发送。
- 新增 Python 依赖：`qrcode==8.3.1`（已加入 `xiaoli_desktop/requirements.txt`）。
- `payment_mode=mock` 当前保留：支付确认二维码是本地页面，不代表支付网关；
  `order_mode=real` 时页面确认后由服务端调 `/order/pay`。
- `search_channel_code` 空=全部授权渠道；填渠道编码（如
  `HANG_BAN_GUAN_JIA_FEN_XIAO`）可降低查价耗时。真实模式测试时请选择可售报价。
- 真实接口路径可在 config 覆盖：`verify_path`、`create_path`、`pay_path`、
  `issue_path`、`query_path`；默认值就是本说明的 `/openapi/v1/aggregation/...`。
- DPAPI 绑定当前 Windows 用户/机器；换机或换用户需重新生成密文。

## 真实接口（已接入）

真实模式（`order_mode=real`）已接入：

1. 查价：`POST /openapi/v1/aggregation/quote/search`（已有）
2. 验价：`POST /openapi/v1/aggregation/quote/verify`
3. 创单：`POST /openapi/v1/aggregation/order/create`
4. 支付：`POST /openapi/v1/aggregation/order/pay`
5. 出票：`POST /openapi/v1/aggregation/order/issue`
6. 查单：`POST /openapi/v1/aggregation/order/query`
7. 取消：接口未接入本机流程（平台 `/order/cancel` 目前未封成工具）

请求使用现有 `upstream_token_enc` 中的 TripDesk-Lite Bearer token，统一校验
`code=0`。创单/支付/出票/查单都以 `procurementNo` 幂等；出票后查单异步等待，
以 `/order/query` 的 `ISSUED + tickets[].ticketNo` 为准。

真实模式实测过一次全流程（2026-12-23）：国内北京→上海、`HANG_BAN` 渠道、
报价可售；查价→验价→创单→支付确认→提交出票→查单最终返回真实票号。
注意：真实模式会实际创建订单/提交出票，测试前要确认乘机人和票价。

## 已知第一版边界

- `stub` 是测试方，不会真实下单/出票；`real` 会调用真实聚合接口。
- 支付确认页本身不扣款；真实模式的服务端支付确认取决于平台授权和账户余额/结算。
- 国内单程、一位成人、身份证；不支持国际/港澳台、往返、儿童/婴儿、退改。
- 每页 5 班、按最低含税价排序；不等于全部报价。
- 城市映射有限；未识别时可传 IATA 三字码。
- `chat_ref` 用当前微信会话名；标题 OCR 变体会归并到已知会话，但标题错字
  较多/多个相似会话时保守不猜。正式产品应改用稳定会话 ID。
- 上游是 HTTP 明文地址；生产应改 HTTPS/可信内网并轮换 token。
- “头等舱/公务舱”标签按基础舱位映射，J 舱销售舱 A/F 显示头等舱。
