---
name: target-price-monitor
description: This skill should be used when the user provides a spreadsheet
  (xlsx/csv) containing SKUs and Target.com product links and asks to
  fetch/scrape the current front-end prices, regular/list prices, discounts,
  availability, star ratings and review counts. Typical triggers include
  "抓取价格", "查前台价", "帮我抓 Target 商品价格", "把链接的价格抓下来",
  "更新价格表", "抓评论和评星". Uses Target's internal RedSky API (fast, reliable)
  instead of browser automation.
agent_created: true
allowed-tools: null
---

# Target Price Monitor

## Purpose

Fetch current front-end prices for Target.com product links from a user-supplied spreadsheet. For each row, output SKU, URL, TCIN, product title, current price, regular price, price type, discount, and status, then deliver an Excel file with a detail sheet and a summary sheet.

## When to use

- User supplies an xlsx/csv with SKU + product-link columns and asks to scrape/fetch prices.
- User asks to update an existing price table with the latest Target front-end prices.
- User asks "能抓到价格吗 / 帮我抓前台数据" for Target links.

## Key technical facts (read first)

- **Target serves NO price in the server-rendered HTML.** `__NEXT_DATA__` contains `"isProductDetailServerSideRenderPriceEnabled": false`. Prices are fetched client-side via API. Plain `requests.get(product_url)` will NOT contain any price.
- **Browser automation (Playwright) is NOT the right tool here.** It can render the page, but prices are not exposed in the DOM either (no `$xx.xx` in body/content). The legacy `price_monitor.py` Amazon-selector approach fails on Target.
- **Correct approach: call Target's internal RedSky API directly**, using the public front-end API key found in the page's `__CONFIG__`:
  - Endpoint: `https://redsky.target.com/redsky_aggregations/v1/web/pdp_server_v1` — this one returns price **and** ratings/reviews in one call (`pdp_client_v1` has no ratings data)
  - Key: `9f36aeafbe60771e321a7cc95a78140772ab3e96`
  - Required params: `key`, `tcin`, `pricing_store_id` (default 3991), `visitor_id`, `has_pricing_store_id=true`, `is_bot=false`, `skip_variation_hierarchy=true`
  - **PerimeterX (HTTP 435) protection**: rotate `visitor_id` (new UUID per request) and send full browser headers (`Accept-Language`, `sec-fetch-*`). Retry with 1–3 s exponential backoff. This drops the block rate from ~30% to near zero.
  - Price fields at `data.product.price`: `current_retail`, `formatted_current_price`, `reg_retail`, `formatted_comparison_price`, `formatted_current_price_type`, `save_percent`
  - Rating fields at `data.product.ratings_and_reviews.statistics`: `rating.average`, `review_count` (or `rating.count`); absent/empty means no reviews → record `0/0`
  - Title at `data.product.item.product_description.title`
  - Extract TCIN from URL with regex `/A-(\d{6,})` (take the **last** match)
- See `references/redsky_api.md` for full parameter/response details and pitfalls.

## Workflow

### Step 1 — Inspect the input file
1. Confirm the file exists; note its absolute path.
2. Read a few rows to identify the SKU column and URL column names. Common aliases are handled automatically (`SKU/商品SKU/货号`, `URL/商品链接/链接`). If the columns are non-standard, pass `--sku-col` / `--url-col` (column name or 1-based index).
3. Check the URL format. Valid Target product URLs look like `https://www.target.com/p/.../A-1011180893` or `https://www.target.com/p/-/A-1011180893`. Rows with text like "无需上架", "listing里无", "不上架", empty cells, or non-Target links have no TCIN and will be marked as no-effective-link.

### Step 2 — Run the bundled script
Use the isolated Python venv that has `requests` and `openpyxl`:

```bash
PYTHONIOENCODING=utf-8 C:/Users/may/.workbuddy/binaries/python/envs/default/Scripts/python.exe \
  C:/Users/may/.workbuddy/skills/target-price-monitor/scripts/fetch_target_prices.py \
  --input "<绝对输入路径>" \
  --output "<绝对输出路径>"
```

Optional flags:
- `--sku-col <列名或列号>` / `--url-col <列名或列号>` — when auto-detection fails
- `--store-id <门店ID>` — default 3991; use a store ID matching the user's usual region only if they ask
- `--delay-min / --delay-max` — request spacing, default 0.15–0.45s

If the venv is missing, create it and install deps:
```bash
C:/Users/may/.workbuddy/binaries/python/versions/3.13.12/python.exe -m venv C:/Users/may/.workbuddy/binaries/python/envs/default
C:/Users/may/.workbuddy/binaries/python/envs/default/Scripts/python.exe -m pip install requests openpyxl
```

For ~100+ rows, run in background and monitor the log file (progress prints every 10 rows). Expect roughly 2–4 minutes; the API occasionally times out and is retried once.

### Step 3 — Verify results
1. Open the output xlsx and confirm the `汇总` sheet counts: total rows = success + 404 + no-link.
2. Spot-check 3–5 successful rows against the historical `price_log.csv` (in the same folder as older tables) if available, to catch price-drift or wrong-store issues.
3. A 404 from the API means the product page itself returns "Product not found" — it is genuinely delisted, not a scrape failure. Spot-check one or two by visiting the URL if the user disputes it.
4. A "Failed: ..." status (other than 404) usually means a transient timeout; rerun the script — it re-fetches all rows and overwrites the output.
5. **Malformed concatenated URLs (two product URLs glued together)** — e.g. `https://www.target.com/p/-/A-111https:/www.target.com/p/-/A-222`. Target's router resolves the **last** TCIN in such a string, which is what the user sees in the browser. The bundled `extract_tcin()` already takes the last `/A-(\d+)` match to match browser behavior. If a user disputes a price, check whether the URL contains more than one `/A-<digits>` and verify which product the browser actually lands on (read `page.title()` / final page's TCIN via Playwright) before deciding which price is correct.
6. **Output file locked by Excel** — if `wb.save()` raises `PermissionError` or `cp` says "Device or resource busy", the output xlsx is open in Excel (a `~$...xlsx` lock file will be present). Save to a new filename (e.g. `*_修正版.xlsx`) and tell the user to close Excel before replacing the original.

### Step 4 — Deliver
- Present the output xlsx (open_result_view) and attach it via deliver_attachments.
- Report a short summary in a table: total rows / success / products with reviews / delisted 404 / no effective link / success rate, plus 2–3 price+rating examples.
- The `Prices` sheet columns are: `SKU | URL | TCIN | 商品名称 | 当前价 | 当前价(数值) | 原价 | 原价(数值) | 价格类型 | 折扣% | 评星 | 评论数 | 评分/评论 | 状态 | 抓取时间`. `评分/评论` uses the same `评星/评论数` format as the `Target价格登记.xlsx` master table (e.g. `4.9/8`), so it can be pasted into the daily column directly.
- Note any non-standard situations (e.g. all rows 404, wrong column detection) explicitly.

## Status vocabulary used in output

| Status | Meaning |
|---|---|
| 成功 | Price fetched; current price, regular price, discount, rating and review count populated (rating may be 0/0) |
| 链接失效（商品已下架 404） | TCIN extracted but API/page returns 404 — product delisted |
| 无有效链接（源表标注无需上架/无listing/空值） | No Target URL / no TCIN in source row |
| Failed: ... | Transient network/parse error — safe to rerun |

## Pitfalls

- Do NOT try Playwright/bs4 scraping for price; it wastes time and yields nothing.
- Do NOT use `pip.exe` directly from the venv on this machine — it may raise `Permission denied`; use `python -m pip install ...` instead.
- API key and visitor_id above are the public front-end values; they are not secrets. If Target rotates them, extract fresh values from a product page's `__CONFIG__` (`services.redsky.apiKey`) and update the script.
- Prices are store-dependent in principle. Default store 3991 worked for the user's prior table; keep it unless told otherwise.
- Append the run note to the workspace memory file after finishing (per workspace memory rules).
