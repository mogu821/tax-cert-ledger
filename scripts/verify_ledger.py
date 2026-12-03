# -*- coding: utf-8 -*-
"""重算后校验台账勾稽关系。

用法:
    python3 verify_ledger.py 预缴税款台账.xlsx
"""
import argparse
import json
from pathlib import Path

try:
    import openpyxl
except ImportError:
    import subprocess
    import sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl>=3.1.0"])
    import openpyxl


def find_row(ws, label, col=1):
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, col).value == label:
            return r
    return None


def main():
    ap = argparse.ArgumentParser(description="校验预缴税款台账勾稽")
    ap.add_argument("input", help="已重算的 xlsx 路径")
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.input, data_only=True)
    result = {"input": str(Path(args.input).resolve()), "checks": [], "status": "success"}

    for name in ("税费汇总", "完税明细", "凭证清单"):
        if name not in wb.sheetnames:
            result["status"] = "failed"
            result["checks"].append(f"缺少工作表: {name}")

    if result["status"] == "success":
        s = wb["税费汇总"]
        v = wb["凭证清单"]
        d = wb["完税明细"]

        r_total = find_row(s, "合计")
        r_ledger = find_row(s, "台账合计（元）")
        r_vouchers = find_row(s, "凭证清单合计（元）")
        r_diff = find_row(s, "差额（应为0）")
        if None in (r_total, r_ledger, r_vouchers, r_diff):
            result["status"] = "failed"
            result["checks"].append("汇总表缺少合计行或勾稽区")
        else:
            ledger_total = s.cell(r_ledger, 2).value
            voucher_total = s.cell(r_vouchers, 2).value
            ledger_diff = s.cell(r_diff, 2).value
            result["ledger_total"] = ledger_total
            result["voucher_total"] = voucher_total
            result["summary_diff"] = ledger_diff
            if ledger_total is None or voucher_total is None or ledger_diff is None:
                result["status"] = "failed"
                result["checks"].append("公式无缓存值，请先运行 recalc.py 重算")

        r_v_total = find_row(v, "合计")
        if r_v_total is None:
            result["status"] = "failed"
            result["checks"].append("凭证清单缺少合计行")
        else:
            per_voucher = []
            for r in range(2, r_v_total):
                no = v.cell(r, 3).value
                diff = v.cell(r, 7).value
                per_voucher.append({"voucher_no": no, "diff": diff})
                if diff is None or abs(diff) > 0.01:
                    result["status"] = "failed"
                    result["checks"].append(f"凭证 {no} 差额异常: {diff}")
            result["per_voucher"] = per_voucher
            result["detail_rows"] = d.max_row - 1
            result["voucher_rows"] = r_v_total - 2

        if result.get("summary_diff") is not None and abs(result["summary_diff"]) > 0.01:
            result["status"] = "failed"
            result["checks"].append(f"汇总与凭证清单差额异常: {result['summary_diff']}")

    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
