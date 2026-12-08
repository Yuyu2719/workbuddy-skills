# Target RedSky API 参考

## 概述

Target 商品详情页的价格由前端 JS 调用 RedSky GraphQL-like 接口异步加载，服务端 HTML 与渲染后 DOM 都不含价格文本。直接调用该接口是获取前台价格最可靠的方式。

## 接口

```
GET https://redsky.target.com/redsky_aggregations/v1/web/pdp_server_v1
```

> `pdp_client_v1` 只返回价格，不含评分/评论；`pdp_server_v1` 一次返回价格 + `ratings_and_reviews` 统计 + 最近评论。脚本已切换到 `pdp_server_v1`。

### 参数

| 参数 | 值 | 说明 |
|---|---|---|
| `key` | `9f36aeafbe60771e321a7cc95a78140772ab3e96` | 前端公开 API key，来自商品页 `__CONFIG__.services.redsky.apiKey` |
| `tcin` | 如 `1011180893` | Target 商品 ID，从 URL 的 `/A-(\d+)` 提取 |
| `pricing_store_id` | 如 `3991` | 定价门店 ID，影响价格；默认 3991 |
| `visitor_id` | 32 位十六进制串 | 任意固定值即可，如 `0123456789ABCDEF0123456789ABCDEF` |
| `has_pricing_store_id` | `true` | 必须 |
| `is_bot` | `false` | 必须 |
| `skip_variation_hierarchy` | `true` | 建议，简化响应 |

### 请求头

```
User-Agent: Mozilla/5.0 ... Chrome/131.0.0.0 Safari/537.36
Accept: application/json
Referer: https://www.target.com/
Origin: https://www.target.com
```

### 响应关键路径

```
data.product.price.current_retail              # 当前价数值，如 89.99
data.product.price.formatted_current_price     # 格式化当前价，如 "$89.99"
data.product.price.reg_retail                  # 原价数值，如 139.99
data.product.price.formatted_comparison_price  # 格式化原价，如 "$139.99"
data.product.price.formatted_current_price_type# "sale" / "reg"
data.product.price.save_percent                # 折扣百分比
data.product.item.product_description.title    # 商品标题
data.product.item.enrichment.buy_url           # 规范商品 URL
data.product.ratings_and_reviews.statistics.rating.average  # 平均评星，如 4.88
data.product.ratings_and_reviews.statistics.review_count    # 评论数，如 8
```

评分/评论缺失（新品无人评价）时 `ratings_and_reviews` 可能不存在，按 `0/0` 记录，与 `Target价格登记.xlsx` 的历史写法一致。

### HTTP 状态

- `200`：正常，检查 `data.product` 是否存在
- `404`：商品不存在/已下架，对应页面显示 "Product not found"
- `435`：PerimeterX 人机验证拦截。`pdp_server_v1` 上较常见，脚本通过「每次请求换新 `visitor_id`（UUID）+ 完整浏览器 header + 1/2/3 s 退避重试」解决；仍失败则增大 `--delay-min/max`
- `429` / `5xx`：限流或服务端错误，脚本会重试多次；仍失败则增大 `--delay-min/max`

## TCIN 提取（重要坑）

- 正常链接只含一个 `/A-<TCIN>`。但源表偶有**两条 URL 粘连**的脏数据，如：
  `https://www.target.com/p/-/A-1012490709https:/www.target.com/p/-/A-1012625083`
  此串同时包含 `1012490709` 与 `1012625083` 两个 TCIN。
- **Target 路由以最后一个 TCIN 为准**——浏览器访问该畸形链接，落地页标题为 1012625083 的商品，页面内出现的 TCIN 也只有 1012625083。
- 因此 `extract_tcin()` 必须用 `re.findall` 取**最后一个**匹配（已实现），不能用 `re.search` 取第一个，否则会抓成另一个商品的价（曾把 Offset Smoker $209.99 误抓成 Side Table $159.99）。
- 遇到用户对价格有异议时，先用 Playwright 打开该 URL，读 `page.title()` 与页面内 TCIN，确认浏览器实际落地的是哪款。

## 排查记录

- 服务端 HTML 中 `__NEXT_DATA__.props.pageProps.isProductDetailServerSideRenderPriceEnabled = false`，确认价格不SSR。
- 用 Playwright 渲染后 `body.inner_text()` 与 `page.content()` 中均无 `current_retail`、`$xx.xx`、`itemprop=price` 等字段，确认浏览器渲染也拿不到价格。
- 页面 `window.__CONFIG__` JSON 中 `services.redsky.apiKey` 即上述 key；若失效，重新访问任一商品页提取新值。

## 性能与稳定性

- 单次请求通常 < 1s；偶发超时（12s）由脚本重试。
- 129 行全量约 3 分钟（Session 复用连接 + 随机延迟 0.15–0.45s）。
- 使用 `requests.Session` 复用连接显著快于每次 `requests.get`。
