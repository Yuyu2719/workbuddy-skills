#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Target 前台商品价格 / 评分 / 评论抓取脚本（RedSky pdp_server_v1 接口方案）

用法：
  python fetch_target_prices.py --input <表格路径> [--output <输出路径>]
                                [--sku-col <列名>] [--url-col <列名>]
                                [--store-id <门店ID>] [--delay-min 0.35] [--delay-max 0.75]

默认行为：
  - 自动识别 SKU 列和 URL 列（按常见列名匹配，找不到则取第 1、2 列）
  - 从 URL 提取 /A-(\\d+) 作为 TCIN（取最后一个，兼容粘连链接）
  - 调用 pdp_server_v1 一次拿到前台价格 + 评分 + 评论数
  - 输出 xlsx：Prices 明细 + 汇总 sheet
"""
import argparse
import csv
import random
import re
import sys
import time
import uuid
from datetime import datetime
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

API = "https://redsky.target.com/redsky_aggregations/v1/web/pdp_server_v1"
KEY = "9f36aeafbe60771e321a7cc95a78140772ab3e96"
HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/131.0.0.0 Safari/537.36"),
    "Accept": "application/json",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.target.com/",
    "Origin": "https://www.target.com",
    "sec-fetch-site": "same-site",
    "sec-fetch-mode": "cors",
    "sec-fetch-dest": "empty",
}
SESSION = requests.Session()
SESSION.headers.update(HEADERS)

STATUS_OK = "成功"
STATUS_NOURL = "无有效链接（源表标注无需上架/无listing/空值）"
STATUS_404 = "链接失效（商品已下架 404）"

SKU_NAMES = {"sku", "商品sku", "商品编码", "item", "item编号", "货号", "编码", "编号", "skuid", "msku"}
URL_NAMES = {"url", "链接", "商品链接", "商品地址", "网址", "url链接", "商品url", "link", "producturl", "商品网址"}


def read_table(path):
    """读取 xlsx / csv，返回 (header_list, rows)。"""
    p = Path(path)
    if p.suffix.lower() == ".csv":
        with p.open("r", encoding="utf-8-sig", newline="") as f:
            data = list(csv.reader(f))
        if not data:
            return [], []
        return [str(x).strip() for x in data[0]], [list(r) for r in data[1:]]
    wb = load_workbook(p, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []
    return [("" if v is None else str(v).strip()) for v in rows[0]], [list(r) for r in rows[1:]]


def find_col(header, given, candidates, fallback):
    if given:
        if given.isdigit():
            idx = int(given) - 1
            return idx if 0 <= idx < len(header) else fallback
        for i, h in enumerate(header):
            if h.lower() == given.lower():
                return i
        return fallback
    for i, h in enumerate(header):
        key = re.sub(r"[\s_\-（）()]", "", h.lower())
        if key in candidates:
            return i
    return fallback


def extract_tcin(url):
    if not url:
        return None
    # 一条链接可能意外粘连了多个商品 URL。Target 路由以最后一个 TCIN 为准，
    # 因此必须取最后一个匹配，否则会抓错商品的价格。
    matches = re.findall(r"/A-(\d{6,})", str(url))
    return matches[-1] if matches else None


def fetch(tcin, store_id, retries=4, timeout=15):
    params = {
        "key": KEY,
        "tcin": tcin,
        "pricing_store_id": store_id,
        "has_pricing_store_id": "true",
        "is_bot": "false",
        "skip_variation_hierarchy": "true",
    }
    last = None
    for attempt in range(retries):
        try:
            # 每次请求换一个 visitor_id，显著降低 PerimeterX 拦截率
            params["visitor_id"] = uuid.uuid4().hex.upper()
            r = SESSION.get(API, params=params, timeout=timeout)
            if r.status_code == 404:
                return {"status": STATUS_404}
            if r.status_code != 200:
                last = f"HTTP {r.status_code}"
                time.sleep(1.0 + 1.1 * attempt)  # 435/429 拦截后指数退避
                continue
            product = (r.json().get("data") or {}).get("product") or {}
            if not product:
                last = "no product"
                time.sleep(0.8)
                continue
            price = product.get("price") or {}
            # 部分多规格商品只返回 current_retail_min / reg_retail_max（区间价），
            # 没有 current_retail / reg_retail。数值列取区间下限，文本列保留原文。
            def pick_num(*keys):
                for k in keys:
                    v = price.get(k)
                    if v is not None:
                        return v
                return None

            def pick_from_text(text):
                m = re.search(r"\$\s*([\d,]+\.?\d*)", str(text or ""))
                return float(m.group(1).replace(",", "")) if m else None

            current_value = pick_num("current_retail", "current_retail_min")
            reg_value = pick_num("reg_retail", "reg_retail_min", "reg_retail_max")
            formatted_current = price.get("formatted_current_price") or ""
            formatted_reg = price.get("formatted_comparison_price") or ""
            if current_value is None:
                current_value = pick_from_text(formatted_current)
            if reg_value is None:
                reg_value = pick_from_text(formatted_reg)
            item = product.get("item") or {}
            desc = item.get("product_description") or {}
            enrich = item.get("enrichment") or {}
            stats = (product.get("ratings_and_reviews") or {}).get("statistics") or {}
            rating = stats.get("rating") or {}
            avg = rating.get("average")
            review_count = stats.get("review_count")
            if avg is None:
                avg = 0
            if review_count is None:
                review_count = rating.get("count", 0) or 0
            return {
                "status": STATUS_OK,
                "title": desc.get("title") or enrich.get("title") or "",
                "price": formatted_current,
                "value": current_value,
                "reg": formatted_reg,
                "reg_value": reg_value,
                "ptype": price.get("formatted_current_price_type") or "",
                "save": price.get("save_percent") or "",
                "rating": avg,
                "reviews": review_count,
                "rating_review": f"{avg}/{review_count}",
            }
        except Exception as e:
            last = repr(e)
            time.sleep(0.8 + 0.8 * attempt)
    return {"status": f"Failed: {last}"}


def main():
    ap = argparse.ArgumentParser(description="抓取 Target 商品前台价格与评分评论")
    ap.add_argument("--input", required=True, help="输入 xlsx/csv 路径，含 SKU 与商品链接两列")
    ap.add_argument("--output", help="输出 xlsx 路径，默认 <输入文件名>_prices.xlsx")
    ap.add_argument("--sku-col", help="SKU 列名或 1-based 列号，可选")
    ap.add_argument("--url-col", help="URL 列名或 1-based 列号，可选")
    ap.add_argument("--store-id", default="3991", help="pricing_store_id，默认 3991")
    ap.add_argument("--delay-min", type=float, default=0.35)
    ap.add_argument("--delay-max", type=float, default=0.75)
    args = ap.parse_args()

    src = Path(args.input)
    if not src.exists():
        print(f"输入文件不存在: {src}", file=sys.stderr)
        sys.exit(1)

    header, rows = read_table(src)
    if not header:
        print("表格为空", file=sys.stderr)
        sys.exit(1)

    si = find_col(header, args.sku_col, SKU_NAMES, 0)
    ui = find_col(header, args.url_col, URL_NAMES, 1 if len(header) > 1 else 0)
    print(f"表头: {header}", flush=True)
    print(f"识别到 SKU 列: [{si}]{header[si] if si < len(header) else ''} | URL 列: [{ui}]{header[ui] if ui < len(header) else ''}", flush=True)

    out = Path(args.output) if args.output else src.with_name(src.stem + "_prices.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Prices"
    heads = ["SKU", "URL", "TCIN", "商品名称", "当前价", "当前价(数值)", "原价", "原价(数值)",
             "价格类型", "折扣%", "评星", "评论数", "评分/评论", "状态", "抓取时间"]
    ws.append(heads)
    for c in range(1, len(heads) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
        cell.alignment = Alignment(horizontal="center")

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ok = fail404 = nourl = failed = with_reviews = 0
    total = len(rows)
    for idx, row in enumerate(rows, 1):
        sku = row[si] if si < len(row) else None
        url = row[ui] if ui < len(row) else None
        tcin = extract_tcin(url)
        if not tcin:
            res = {"status": STATUS_NOURL}
            nourl += 1
        else:
            res = fetch(tcin, args.store_id)
            time.sleep(random.uniform(args.delay_min, args.delay_max))
            if res["status"] == STATUS_OK:
                ok += 1
                if res.get("reviews"):
                    with_reviews += 1
            elif res["status"] == STATUS_404:
                fail404 += 1
            else:
                failed += 1
        ws.append([
            sku, url, tcin,
            res.get("title", ""), res.get("price", ""), res.get("value"),
            res.get("reg", ""), res.get("reg_value"), res.get("ptype", ""),
            res.get("save", ""), res.get("rating", ""), res.get("reviews", ""),
            res.get("rating_review", ""), res["status"], now,
        ])
        if idx % 10 == 0 or idx == total:
            print(f"进度 {idx}/{total} 成功{ok} 下架404:{fail404} 无链接:{nourl} 失败:{failed} 有评论:{with_reviews}", flush=True)

    for r in range(2, ws.max_row + 1):
        c = ws.cell(row=r, column=14)
        if c.value == STATUS_OK:
            c.fill = PatternFill("solid", fgColor="C6EFCE")
            c.font = Font(color="006100")
        else:
            c.fill = PatternFill("solid", fgColor="FFEB9C")
            c.font = Font(color="9C6500")
    ws.freeze_panes = "A2"
    for col, w in {"A": 22, "B": 55, "C": 14, "D": 60, "N": 20, "O": 20}.items():
        ws.column_dimensions[col].width = w
    for col in "EFGHIJKLM":
        ws.column_dimensions[col].width = 16

    s = wb.create_sheet("汇总")
    valid = ok + fail404 + failed
    s.append(["统计项", "数量"])
    for item in [
        ("源表商品行数", total),
        ("成功抓取到价格", ok),
        ("其中有评论的商品", with_reviews),
        ("链接失效（商品已下架 404）", fail404),
        ("无有效链接（无需上架/无listing/空值）", nourl),
        ("其他失败（网络/拦截）", failed),
        ("有效链接抓取成功率", f"{ok / valid * 100:.1f}%" if valid else "N/A"),
        ("抓取时间", now),
    ]:
        s.append(item)
    for c in s[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
    s.column_dimensions["A"].width = 46
    s.column_dimensions["B"].width = 22

    wb.save(out)
    print(f"完成: 成功 {ok} / 下架404 {fail404} / 无链接 {nourl} / 失败 {failed} / 有评论 {with_reviews} / 总计 {total}", flush=True)
    print(f"输出: {out}", flush=True)


if __name__ == "__main__":
    main()
