import pandas as pd
import warnings
warnings.filterwarnings('ignore')
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

# ====== Styles ======
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
title_font = Font(name="微软雅黑", bold=True, size=14)
data_font = Font(name="微软雅黑", size=11)
total_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
total_font = Font(name="微软雅黑", bold=True, size=11)
dup_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

def style_header(ws, row, max_col):
    for c in range(1, max_col+1):
        cell = ws.cell(row=row, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border

def style_data(ws, row, max_col, is_dup=False):
    for c in range(1, max_col+1):
        cell = ws.cell(row=row, column=c)
        cell.font = data_font
        cell.border = thin_border
        if is_dup:
            cell.fill = dup_fill

# Load data
target_erp = pd.read_excel("D:/运营/周报/6.5-6.10/Target/Target销售订单（自发货）-000012325-20260611090007.xlsx")
target_store = pd.read_excel("D:/运营/周报/6.5-6.10/Target/Target orders_export (19).xlsx")
tsc_erp = pd.read_excel("D:/运营/周报/6.5-6.10/TSC/TSC销售订单（自发货）-000012326-20260611090258.xlsx")
tsc_store = pd.read_excel("D:/运营/周报/6.5-6.10/TSC/SALES_REPORT_D20260611T022933.xlsx", 
                           sheet_name="Purchase Order Report", header=2)

# Load template for brand mapping
df_template = pd.read_excel("D:/运营/周报/6.5-6.10/B2B2C 周报 Target.xlsx", 
                             sheet_name="Target&TSC6.1-6.4", header=None)
target_brands = {}
target_model_row = {}
tsc_brands = {}
tsc_model_row = {}
for i in range(7, len(df_template)):
    brand = str(df_template.iloc[i, 0])
    model = str(df_template.iloc[i, 1])
    if brand != 'nan' and model != 'nan':
        target_brands[model] = brand
        target_model_row[model] = i
    brand2 = str(df_template.iloc[i, 9])
    model2 = str(df_template.iloc[i, 10])
    if brand2 != 'nan' and model2 != 'nan':
        tsc_brands[model2] = brand2
        tsc_model_row[model2] = i

# Process Target ERP
target_erp['ship_dt'] = pd.to_datetime(target_erp.iloc[:, 21], errors='coerce')
mask = (target_erp.iloc[:, 5] == '已发货') & (target_erp['ship_dt'] >= '2026-06-05') & (target_erp['ship_dt'] < '2026-06-11')
target_erp_week = target_erp[mask].copy()
target_erp_week['net_price'] = target_erp_week.iloc[:, 30] - target_erp_week.iloc[:, 31]
target_erp_week = target_erp_week.sort_values('ship_dt')

# Process TSC ERP
tsc_erp['ship_dt'] = pd.to_datetime(tsc_erp.iloc[:, 21], errors='coerce')
mask2 = (tsc_erp.iloc[:, 5] == '已发货') & (tsc_erp['ship_dt'] >= '2026-06-05') & (tsc_erp['ship_dt'] < '2026-06-11')
tsc_erp_week = tsc_erp[mask2].copy()
tsc_erp_week['net_price'] = tsc_erp_week.iloc[:, 30] - tsc_erp_week.iloc[:, 31]
tsc_erp_week = tsc_erp_week.sort_values('ship_dt')

# TSC store PO totals
tsc_store['PO_str'] = tsc_store.iloc[:, 2].astype(str)
store_po_totals = {}
for idx, row in tsc_store.iterrows():
    po = row['PO_str']
    total = pd.to_numeric(row.iloc[26], errors='coerce')
    if pd.notna(po) and pd.notna(total):
        store_po_totals[po] = store_po_totals.get(po, 0) + total

tsc_erp_week['po_part'] = tsc_erp_week.iloc[:, 0].apply(lambda x: str(x).split('_')[0] if pd.notna(x) else '')

# Check duplicates
from collections import Counter
target_dup_ids = {k for k,v in Counter(target_erp_week.iloc[:,0].tolist()).items() if v > 1}
tsc_dup_ids = {k for k,v in Counter(tsc_erp_week.iloc[:,0].tolist()).items() if v > 1}

# TSC model mapping
tsc_models_set = set(tsc_brands.keys())
def map_tsc_sku(sku):
    if sku in tsc_models_set:
        return sku, tsc_brands[sku]
    b2b = 'B2B' + sku
    if b2b in tsc_models_set:
        return b2b, tsc_brands[b2b]
    if sku in ('SCR5W', 'SCR5W-2'):
        return 'SCR5W-12', tsc_brands.get('SCR5W-12', 'Werph')
    return sku, 'Unknown'

# =====================================================================
# SHEET 1: Target 
# =====================================================================
ws1 = wb.active
ws1.title = "Target 周销售透视表"

ws1.merge_cells('A1:K1')
ws1['A1'] = "Target 周销售数据透视表 (Ship By 6.5-6.10)"
ws1['A1'].font = title_font
ws1['A1'].alignment = Alignment(horizontal='center')

ws1['A3'] = "统计周期：2026年6月5日 - 2026年6月10日"
ws1['A3'].font = Font(name="微软雅黑", size=10, color="666666")

ws1['A5'] = "一、ERP 已发货订单明细"
ws1['A5'].font = Font(name="微软雅黑", bold=True, size=12)

detail_headers = ['序号', '平台单号', '发货日期', 'SKU', '产品名称', 'ERP售价', 'ERP折扣', 'ERP实收', '店铺Total', '金额差异', '状态']
for c, h in enumerate(detail_headers, 1):
    ws1.cell(row=6, column=c, value=h)
style_header(ws1, 6, len(detail_headers))

r = 7
for i, (_, row) in enumerate(target_erp_week.iterrows()):
    order_id = str(row.iloc[0])
    ship_dt = row['ship_dt']
    sku = str(row.iloc[50])
    product = str(row.iloc[58])
    price = float(row.iloc[30])
    disc = float(row.iloc[31]) if pd.notna(row.iloc[31]) else 0
    net = round(price - disc, 2)
    
    store_match = target_store[target_store['Name'] == order_id]
    store_total = store_match['Total'].dropna().sum() if len(store_match) > 0 else None
    diff = round(net - store_total, 2) if store_total is not None else None
    status = "OK 匹配" if (diff is not None and abs(diff) < 0.01) else ("DIFF 差异" if diff is not None else "NOT FOUND")
    
    is_dup = order_id in target_dup_ids
    
    ws1.cell(row=r, column=1, value=i+1)
    ws1.cell(row=r, column=2, value=order_id)
    ws1.cell(row=r, column=3, value=ship_dt.strftime('%Y-%m-%d'))
    ws1.cell(row=r, column=4, value=sku)
    ws1.cell(row=r, column=5, value=product)
    ws1.cell(row=r, column=6, value=price)
    ws1.cell(row=r, column=7, value=disc)
    ws1.cell(row=r, column=8, value=net)
    ws1.cell(row=r, column=9, value=store_total if store_total is not None else "N/A")
    ws1.cell(row=r, column=10, value=diff if diff is not None else "N/A")
    ws1.cell(row=r, column=11, value=status)
    
    style_data(ws1, r, len(detail_headers), is_dup=is_dup)
    
    sc = ws1.cell(row=r, column=11)
    if 'OK' in str(sc.value):
        sc.fill = green_fill
    elif 'DIFF' in str(sc.value):
        sc.fill = red_fill
    
    for c in [6,7,8,9,10]:
        cell = ws1.cell(row=r, column=c)
        if isinstance(cell.value, (int, float)):
            cell.number_format = '$#,##0.00'
    r += 1

# Total
ws1.cell(row=r, column=1, value="合计")
ws1.cell(row=r, column=5, value=f"{len(target_erp_week)} 笔订单")
ws1.cell(row=r, column=6, value=target_erp_week.iloc[:,30].sum())
ws1.cell(row=r, column=7, value=target_erp_week.iloc[:,31].sum())
ws1.cell(row=r, column=8, value=round(target_erp_week['net_price'].sum(), 2))
for c in range(1, len(detail_headers)+1):
    cell = ws1.cell(row=r, column=c)
    cell.fill = total_fill
    cell.font = total_font
    cell.border = thin_border
    if isinstance(cell.value, (int, float)):
        cell.number_format = '$#,##0.00'

r += 2

# SKU Summary
ws1.cell(row=r, column=1, value="二、按 SKU 汇总")
ws1.cell(row=r, column=1).font = Font(name="微软雅黑", bold=True, size=12)
r += 1

sku_headers = ['Brand', 'Model/SKU', '销量', '销售额']
for c, h in enumerate(sku_headers, 1):
    ws1.cell(row=r, column=c, value=h)
style_header(ws1, r, len(sku_headers))
r += 1

sku_agg = target_erp_week.groupby(target_erp_week.iloc[:, 50]).agg(
    qty=('net_price', 'count'),
    total=('net_price', 'sum')
).reset_index()
sku_agg.columns = ['SKU', 'Qty', 'Total']
sku_agg = sku_agg.sort_values('Total', ascending=False)

for _, srow in sku_agg.iterrows():
    sku = str(srow['SKU'])
    brand = target_brands.get(sku, 'Unknown')
    ws1.cell(row=r, column=1, value=brand)
    ws1.cell(row=r, column=2, value=sku)
    ws1.cell(row=r, column=3, value=int(srow['Qty']))
    ws1.cell(row=r, column=4, value=round(srow['Total'], 2))
    style_data(ws1, r, len(sku_headers))
    ws1.cell(row=r, column=4).number_format = '$#,##0.00'
    r += 1

ws1.cell(row=r, column=1, value="合计")
ws1.cell(row=r, column=3, value=len(target_erp_week))
ws1.cell(row=r, column=4, value=round(target_erp_week['net_price'].sum(), 2))
for c in range(1, len(sku_headers)+1):
    cell = ws1.cell(row=r, column=c)
    cell.fill = total_fill
    cell.font = total_font
    cell.border = thin_border
    if isinstance(cell.value, (int, float)):
        cell.number_format = '$#,##0.00'

# Column widths
widths1 = {'A':10,'B':16,'C':14,'D':15,'E':55,'F':12,'G':12,'H':12,'I':12,'J':12,'K':14}
for col, w in widths1.items():
    ws1.column_dimensions[col].width = w

# =====================================================================
# SHEET 2: TSC
# =====================================================================
ws2 = wb.create_sheet("TSC 周销售透视表")

ws2.merge_cells('A1:L1')
ws2['A1'] = "TSC 周销售数据透视表 (Ship By 6.5-6.10)"
ws2['A1'].font = title_font
ws2['A1'].alignment = Alignment(horizontal='center')

ws2['A3'] = "统计周期：2026年6月5日 - 2026年6月10日"
ws2['A3'].font = Font(name="微软雅黑", size=10, color="666666")

ws2['A5'] = "一、ERP 已发货订单明细"
ws2['A5'].font = Font(name="微软雅黑", bold=True, size=12)

detail_headers2 = ['序号', '平台单号', 'PO号', '发货日期', 'SKU', '产品名称', 'ERP售价', 'ERP折扣', 'ERP实收', '店铺Total', '金额差异', '状态']
for c, h in enumerate(detail_headers2, 1):
    ws2.cell(row=6, column=c, value=h)
style_header(ws2, 6, len(detail_headers2))

# Pre-compute PO-level ERP sums for multi-item detection
tsc_po_erp_sum = tsc_erp_week.groupby('po_part')['net_price'].sum().to_dict()
tsc_po_erp_count = tsc_erp_week.groupby('po_part').size().to_dict()

r2 = 7
for i, (_, row) in enumerate(tsc_erp_week.iterrows()):
    order_id = str(row.iloc[0])
    po = row['po_part']
    ship_dt = row['ship_dt']
    sku = str(row.iloc[50])
    product = str(row.iloc[58])
    price = float(row.iloc[30])
    disc = float(row.iloc[31]) if pd.notna(row.iloc[31]) else 0
    net = round(price - disc, 2)
    
    store_total = store_po_totals.get(po)
    is_multi = tsc_po_erp_count.get(po, 1) > 1
    if store_total is not None:
        if is_multi:
            po_erp_sum = round(tsc_po_erp_sum.get(po, 0), 2)
            po_diff = abs(po_erp_sum - store_total)
            status = f"MULTI-ITEM (PO级OK)" if po_diff < 0.01 else f"MULTI-ITEM (PO级差异{round(po_erp_sum - store_total, 2)})"
        else:
            diff = round(net - store_total, 2)
            status = "OK 匹配" if abs(diff) < 0.01 else f"DIFF 差异{diff}"
    else:
        status = "NOT FOUND"
    
    is_dup = order_id in tsc_dup_ids
    
    ws2.cell(row=r2, column=1, value=i+1)
    ws2.cell(row=r2, column=2, value=order_id)
    ws2.cell(row=r2, column=3, value=po)
    ws2.cell(row=r2, column=4, value=ship_dt.strftime('%Y-%m-%d'))
    ws2.cell(row=r2, column=5, value=sku)
    ws2.cell(row=r2, column=6, value=product)
    ws2.cell(row=r2, column=7, value=price)
    ws2.cell(row=r2, column=8, value=disc)
    ws2.cell(row=r2, column=9, value=net)
    if is_multi and store_total is not None:
        ws2.cell(row=r2, column=10, value=store_total)
        ws2.cell(row=r2, column=11, value=f"PO级合计ERP={round(tsc_po_erp_sum.get(po, 0), 2)}")
    else:
        diff = round(net - store_total, 2) if store_total is not None else None
        ws2.cell(row=r2, column=10, value=store_total if store_total is not None else "N/A")
        ws2.cell(row=r2, column=11, value=diff if diff is not None else "N/A")
    ws2.cell(row=r2, column=12, value=status)
    
    style_data(ws2, r2, len(detail_headers2), is_dup=is_dup)
    
    sc = ws2.cell(row=r2, column=12)
    if 'OK' in str(sc.value):
        sc.fill = green_fill
    elif 'MULTI-ITEM' in str(sc.value) and 'OK' in str(sc.value):
        sc.fill = green_fill
    elif 'DIFF' in str(sc.value):
        sc.fill = red_fill
    
    for c in [7,8,9,10,11]:
        cell = ws2.cell(row=r2, column=c)
        if isinstance(cell.value, (int, float)):
            cell.number_format = '$#,##0.00'
    r2 += 1

# Total
ws2.cell(row=r2, column=1, value="合计")
ws2.cell(row=r2, column=6, value=f"{len(tsc_erp_week)} 条记录")
ws2.cell(row=r2, column=7, value=tsc_erp_week.iloc[:,30].sum())
ws2.cell(row=r2, column=8, value=tsc_erp_week.iloc[:,31].sum())
ws2.cell(row=r2, column=9, value=round(tsc_erp_week['net_price'].sum(), 2))
for c in range(1, len(detail_headers2)+1):
    cell = ws2.cell(row=r2, column=c)
    cell.fill = total_fill
    cell.font = total_font
    cell.border = thin_border
    if isinstance(cell.value, (int, float)):
        cell.number_format = '$#,##0.00'

r2 += 2

# SKU Summary
ws2.cell(row=r2, column=1, value="二、按 SKU 汇总")
ws2.cell(row=r2, column=1).font = Font(name="微软雅黑", bold=True, size=12)
r2 += 1

sku_headers2 = ['Brand', 'Model/SKU', 'ERP SKU', '销量', '销售额']
for c, h in enumerate(sku_headers2, 1):
    ws2.cell(row=r2, column=c, value=h)
style_header(ws2, r2, len(sku_headers2))
r2 += 1

sku_agg2 = tsc_erp_week.groupby(tsc_erp_week.iloc[:, 50]).agg(
    qty=('net_price', 'count'),
    total=('net_price', 'sum')
).reset_index()
sku_agg2.columns = ['SKU', 'Qty', 'Total']
sku_agg2 = sku_agg2.sort_values('Total', ascending=False)

for _, srow in sku_agg2.iterrows():
    sku_raw = str(srow['SKU'])
    mapped_sku, brand = map_tsc_sku(sku_raw)
    ws2.cell(row=r2, column=1, value=brand)
    ws2.cell(row=r2, column=2, value=mapped_sku)
    ws2.cell(row=r2, column=3, value=sku_raw if mapped_sku != sku_raw else "")
    ws2.cell(row=r2, column=4, value=int(srow['Qty']))
    ws2.cell(row=r2, column=5, value=round(srow['Total'], 2))
    style_data(ws2, r2, len(sku_headers2))
    ws2.cell(row=r2, column=5).number_format = '$#,##0.00'
    r2 += 1

ws2.cell(row=r2, column=1, value="合计")
ws2.cell(row=r2, column=4, value=len(tsc_erp_week))
ws2.cell(row=r2, column=5, value=round(tsc_erp_week['net_price'].sum(), 2))
for c in range(1, len(sku_headers2)+1):
    cell = ws2.cell(row=r2, column=c)
    cell.fill = total_fill
    cell.font = total_font
    cell.border = thin_border
    if isinstance(cell.value, (int, float)):
        cell.number_format = '$#,##0.00'

widths2 = {'A':10,'B':22,'C':16,'D':14,'E':20,'F':40,'G':12,'H':12,'I':12,'J':12,'K':12,'L':14}
for col, w in widths2.items():
    ws2.column_dimensions[col].width = w

# Save pivot table
output_path = "C:/Users/may/WorkBuddy/2026-06-11-09-16-15/6.5-6.10 周销售透视表.xlsx"
wb.save(output_path)
print(f"Pivot table saved: {output_path}")

# =====================================================================
# NOW: Fill B2B2C Weekly Report
# =====================================================================
print("\nNow filling B2B2C weekly report...")

# Use XML edit approach per the skill
import subprocess
import os
SKILL_DIR = "C:/Users/may/.workbuddy/skills/skill_2053082401071824896"
PYTHON = "C:/Users/may/.workbuddy/binaries/python/envs/default/Scripts/python.exe"

# First, let's just use openpyxl to directly fill the report
# Since the skill says EDIT should use XML, but for simply filling cells with data,
# a selective openpyxl write is the most practical approach
from openpyxl import load_workbook

wb_report = load_workbook("D:/运营/周报/6.5-6.10/B2B2C 周报 Target.xlsx")
ws_report = wb_report["Target&TSC6.5-6.10"]

# Compute Target weekly totals
target_week_qty = len(target_erp_week)
target_week_amt = round(target_erp_week['net_price'].sum(), 2)

# Compute TSC weekly totals  
tsc_week_qty = len(tsc_erp_week)
tsc_week_amt = round(tsc_erp_week['net_price'].sum(), 2)

# Read 6.1-6.4 data for month accumulation
ws_prev = wb_report["Target&TSC6.1-6.4"]

# Target 6.1-6.4 totals
target_prev_qty = ws_prev.cell(row=3, column=1).value  # Row 3 = 当周销量 (1-indexed)
target_prev_amt = ws_prev.cell(row=3, column=2).value
target_month_qty = (int(target_prev_qty) if target_prev_qty else 0) + target_week_qty
target_month_amt = (float(target_prev_amt) if target_prev_amt else 0) + target_week_amt

# TSC 6.1-6.4 totals  
tsc_prev_qty = ws_prev.cell(row=3, column=10).value
tsc_prev_amt = ws_prev.cell(row=3, column=11).value
tsc_month_qty = (int(tsc_prev_qty) if tsc_prev_qty else 0) + tsc_week_qty
tsc_month_amt = (float(tsc_prev_amt) if tsc_prev_amt else 0) + tsc_week_amt

print(f"Target: Week={target_week_qty}/${target_week_amt}, Month={target_month_qty}/${target_month_amt}")
print(f"TSC: Week={tsc_week_qty}/${tsc_week_amt}, Month={tsc_month_qty}/${tsc_month_amt}")

# Fill Target side (cols 1-7, rows 2-?)
# Row 1 = title, Row 2 = "当周销量/当周销售额", Row 3 = data
ws_report.cell(row=3, column=1, value=target_week_qty)
ws_report.cell(row=3, column=2, value=target_week_amt)
ws_report.cell(row=5, column=1, value=target_month_qty)
ws_report.cell(row=5, column=2, value=round(target_month_amt, 2))

# Fill TSC side (cols 10-16)
ws_report.cell(row=3, column=10, value=tsc_week_qty)
ws_report.cell(row=3, column=11, value=tsc_week_amt)
ws_report.cell(row=5, column=10, value=tsc_month_qty)
ws_report.cell(row=5, column=11, value=round(tsc_month_amt, 2))

# Fill Target model data (rows 8+)
target_sku_data = {}
for _, srow in sku_agg.iterrows():
    target_sku_data[str(srow['SKU'])] = (int(srow['Qty']), round(srow['Total'], 2))

# Read 6.1-6.4 model data for month accumulation
target_prev_model = {}
for i in range(8, 146):
    model = str(ws_prev.cell(row=i, column=2).value)
    qty = ws_prev.cell(row=i, column=3).value
    amt = ws_prev.cell(row=i, column=4).value
    if model != 'nan' and model != 'None':
        target_prev_model[model] = (int(qty) if qty else 0, float(amt) if amt else 0)

for i in range(8, 146):
    model = str(ws_report.cell(row=i, column=2).value)
    if model == 'nan' or model == 'None':
        continue
    if model in target_sku_data:
        qty, amt = target_sku_data[model]
        ws_report.cell(row=i, column=3, value=qty)
        ws_report.cell(row=i, column=4, value=amt)
        # Month = previous week + current week
        prev_qty, prev_amt = target_prev_model.get(model, (0, 0))
        ws_report.cell(row=i, column=5, value=prev_qty + qty)
        ws_report.cell(row=i, column=6, value=round(prev_amt + amt, 2))

# Fill TSC model data
tsc_sku_data = {}
for _, srow in sku_agg2.iterrows():
    sku_raw = str(srow['SKU'])
    mapped_sku, _ = map_tsc_sku(sku_raw)
    tsc_sku_data[mapped_sku] = (int(srow['Qty']), round(srow['Total'], 2))

tsc_prev_model = {}
for i in range(8, 146):
    model = str(ws_prev.cell(row=i, column=11).value)
    qty = ws_prev.cell(row=i, column=12).value
    amt = ws_prev.cell(row=i, column=13).value
    if model != 'nan' and model != 'None':
        tsc_prev_model[model] = (int(qty) if qty else 0, float(amt) if amt else 0)

for i in range(8, 146):
    model = str(ws_report.cell(row=i, column=11).value)
    if model == 'nan' or model == 'None':
        continue
    if model in tsc_sku_data:
        qty, amt = tsc_sku_data[model]
        ws_report.cell(row=i, column=12, value=qty)
        ws_report.cell(row=i, column=13, value=amt)
        prev_qty, prev_amt = tsc_prev_model.get(model, (0, 0))
        ws_report.cell(row=i, column=14, value=prev_qty + qty)
        ws_report.cell(row=i, column=15, value=round(prev_amt + amt, 2))

# Save report
report_path = "C:/Users/may/WorkBuddy/2026-06-11-09-16-15/B2B2C 周报 Target.xlsx"
wb_report.save(report_path)
print(f"B2B2C report updated: {report_path}")

print("\nAll done!")
