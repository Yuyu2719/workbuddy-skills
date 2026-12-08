# -*- coding: utf-8 -*-
"""
月报两条验证公式通用验算脚本（只读）。

用法：
  python verify_monthly_report.py --file <月报.xlsx> --sheet <月份sheet> \
      --prev-ar <上月应收未收> [--platform target|tsc] \
      [--discount <促销折扣>] [--commission <佣金>] [--aftersale <账单售后费>] [--penalty <罚款>]

说明：
- 读取目标 sheet 的 C5(销售额)/C10(银行收款)/C11(收款订单金额)/C12(应收未收)。
- 公式一：C12 = prev_ar + C5 - C11
- 公式二：Target = C11 - 折扣 - 佣金 - 账单售后费；TSC = C11 - 佣金 - 罚款，结果应等于 C10。
- 默认只读，不会修改源工作簿。WPS 生成的文件若 openpyxl 读不到公式缓存值，
  请用 data_only=True 读取并确认单元格为数值；否则手工从账单核对。
"""
import argparse
import sys

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("需要 openpyxl：pip install openpyxl")


def num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").replace("$", ""))
    except ValueError:
        return 0.0


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--file", required=True)
    p.add_argument("--sheet", required=True)
    p.add_argument("--prev-ar", type=float, required=True, help="上月应收未收 C12")
    p.add_argument("--platform", choices=["target", "tsc"], default="target")
    p.add_argument("--discount", type=float, default=0.0, help="促销折扣 C13")
    p.add_argument("--commission", type=float, default=0.0, help="佣金 C14")
    p.add_argument("--aftersale", type=float, default=0.0, help="账单售后费用 C28 (Target)")
    p.add_argument("--penalty", type=float, default=0.0, help="罚款 (TSC)")
    a = p.parse_args()

    wb = load_workbook(a.file, data_only=True, read_only=True)
    if a.sheet not in wb.sheetnames:
        sys.exit("sheet 不存在: %s；可选: %s" % (a.sheet, ", ".join(wb.sheetnames)))
    ws = wb[a.sheet]

    sales = num(ws["C5"].value)
    bank = num(ws["C10"].value)
    received = num(ws["C11"].value)
    ar = num(ws["C12"].value)
    wb.close()

    f1_expected = a.prev_ar + sales - received
    f1_diff = round(ar - f1_expected, 2)
    if a.platform == "target":
        f2_expected = received - a.discount - a.commission - a.aftersale
    else:
        f2_expected = received - a.commission - a.penalty
    f2_diff = round(bank - f2_expected, 2)

    print("=" * 56)
    print("月报验算（%s / sheet=%s）" % (a.platform, a.sheet))
    print("=" * 56)
    print("销售额 C5           : %.2f" % sales)
    print("银行收款 C10        : %.2f" % bank)
    print("收款订单金额 C11    : %.2f" % received)
    print("应收未收 C12        : %.2f" % ar)
    print("-" * 56)
    print("公式一 应收未收滚动")
    print("  期望 = 上月应收 %.2f + 销售额 %.2f - 收款 %.2f = %.2f"
          % (a.prev_ar, sales, received, f1_expected))
    print("  表内 = %.2f，差额 = %.2f  %s" % (ar, f1_diff, "OK" if abs(f1_diff) < 0.01 else "不一致"))
    print("公式二 银行收款等式")
    print("  期望 = %.2f，表内 = %.2f，差额 = %.2f  %s"
          % (f2_expected, bank, f2_diff, "OK" if abs(f2_diff) < 0.01 else "不一致"))
    print("=" * 56)


if __name__ == "__main__":
    main()
