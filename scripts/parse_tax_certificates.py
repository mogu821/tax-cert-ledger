# -*- coding: utf-8 -*-
"""解析 workbuddy-pdf 提取的完税证明 Markdown 文本，输出结构化 JSON。

用法:
    python3 parse_tax_certificates.py <md文件...> -o vouchers.json
"""
import argparse
import json
import re
from pathlib import Path

NO_RE = re.compile(r"No\s*[●•]?\s*(\d{15,25})", re.I)
DATE_CN_RE = re.compile(r"填发日期[：:]\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")
TAXPAYER_RE = re.compile(r"纳税人识别号\s+(\S+)\s+纳税人名称\s+(.+)")
ROW_RE = re.compile(
    r"^(\d{15,25})\s+(.+?)\s+(.+?)\s+"
    r"(\d{4}-\d{2}-\d{2})\s+至\s+(\d{4}-\d{2}-\d{2})\s+"
    r"(\d{4}-\d{2}-\d{2})\s+([\d,]+\.\d{2})\s*$"
)
TOTAL_RE = re.compile(r"金额合计.*?¥\s*([\d,]+\.\d{2})")
OFFICE_RE = re.compile(r"税务机关[：:]\s*(国家税务总局[^\s]+?税务局)")
DECLARE_RE = re.compile(r"备注[：:]\s*(一般申报|项目部预缴|分期预缴税款|汇总申报|按期申报|预缴申报)")
CONTRACT_RE = re.compile(r"合同名称[：:]\s*(.+?)(?:;|；|$)")
CROSS_RE = re.compile(r"跨区域涉税事项报验管理编号[：:]\s*(.+?)(?:;|；|$)")


def clean_cn(value):
    """清除 PDF 文字层在中文之间插入的空格，如 '项 目'、'〔2025〕 16181 号'。"""
    s = (value or "").strip()
    s = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "", s)
    s = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[〔\[（(])", "", s)
    s = re.sub(r"(?<=[〕\]）)])\s+(?=[\u4e00-\u9fff0-9])", "", s)
    s = re.sub(r"(?<=\d)\s+(?=[号年月日])", "", s)
    s = re.sub(r"\s+(?=[0-9])", "", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip(" ;；:")


def as_amount(value):
    return round(float(value.replace(",", "")), 2)


def first_match(pattern, text, group=1, default=""):
    m = pattern.search(text)
    return clean_cn(m.group(group)) if m else default


def parse_one(path):
    text = Path(path).read_text(encoding="utf-8", errors="replace")
    warnings = []

    voucher_no = first_match(NO_RE, text)
    m = DATE_CN_RE.search(text)
    issue_date = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else ""

    tp = TAXPAYER_RE.search(text)
    taxpayer_id = clean_cn(tp.group(1)) if tp else ""
    taxpayer = clean_cn(tp.group(2)) if tp else ""

    office = first_match(OFFICE_RE, text)
    declare = first_match(DECLARE_RE, text, default="未注明")
    contract = first_match(CONTRACT_RE, text)
    cross_no = first_match(CROSS_RE, text)

    items = []
    for line in text.splitlines():
        row = ROW_RE.match(line.strip())
        if row:
            items.append({
                "original_no": row.group(1).strip(),
                "tax": clean_cn(row.group(2)),
                "item": clean_cn(row.group(3)),
                "period_start": row.group(4),
                "period_end": row.group(5),
                "deposit_date": row.group(6),
                "amount": as_amount(row.group(7)),
            })

    declared_total = TOTAL_RE.search(text)
    total = as_amount(declared_total.group(1)) if declared_total else round(sum(i["amount"] for i in items), 2)
    detail_sum = round(sum(i["amount"] for i in items), 2)
    if abs(total - detail_sum) > 0.01:
        warnings.append(f"{Path(path).name}: 凭证合计 {total} 与明细之和 {detail_sum} 不一致，差额 {round(total-detail_sum,2)}")
    if not voucher_no:
        warnings.append(f"{Path(path).name}: 未识别到完税凭证号")
    if not items:
        warnings.append(f"{Path(path).name}: 未识别到税种明细行")

    voucher = {
        "voucher_no": voucher_no,
        "original_no": items[0]["original_no"] if items else "",
        "issue_date": issue_date,
        "deposit_date": items[0]["deposit_date"] if items else "",
        "period_start": items[0]["period_start"] if items else "",
        "period_end": items[0]["period_end"] if items else "",
        "declare_type": declare,
        "total": total,
        "taxpayer": taxpayer,
        "taxpayer_id": taxpayer_id,
        "tax_office": office,
        "contract": contract,
        "cross_no": cross_no,
        "source_zip": "",
        "source_file": Path(path).stem + ".pdf",
        "items": items,
    }
    return voucher, warnings


def main():
    ap = argparse.ArgumentParser(description="完税证明 Markdown → 结构化 JSON")
    ap.add_argument("inputs", nargs="+", help="md 文件（可多个）")
    ap.add_argument("-o", "--output", required=True, help="输出 JSON 路径")
    args = ap.parse_args()

    vouchers, warnings = [], []
    for p in args.inputs:
        v, w = parse_one(p)
        vouchers.append(v)
        warnings.extend(w)

    vouchers.sort(key=lambda v: (v["issue_date"], v["voucher_no"]))
    taxes = []
    for idx, v in enumerate(vouchers):
        for it in v["items"]:
            taxes.append({
                "voucher_index": idx,
                "voucher_no": v["voucher_no"],
                "tax": it["tax"],
                "item": it["item"],
                "amount": it["amount"],
            })

    base = vouchers[0] if vouchers else {}
    data = {
        "project": base.get("contract", ""),
        "taxpayer": base.get("taxpayer", ""),
        "taxpayer_id": base.get("taxpayer_id", ""),
        "cross_no": base.get("cross_no", ""),
        "tax_office": base.get("tax_office", ""),
        "vouchers": [{k: val for k, val in v.items() if k != "items"} for v in vouchers],
        "taxes": taxes,
        "warnings": warnings,
    }

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "output": str(out),
        "vouchers": len(vouchers),
        "tax_rows": len(taxes),
        "total": round(sum(v["total"] for v in vouchers), 2),
        "warnings": warnings,
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
