#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 Excel / CSV 形式的完税明细读成与本技能统一的 vouchers JSON。

适用场景：已在电子税务局导出「完税凭证明细」「税款缴纳记录」为表格，
或人工把凭证整理成表。输出结构与 parse_tax_certificates.py 完全一致，
可直接交给 build_ledger.py 建账。

用法:
    python read_table_sources.py 明细.xlsx [更多.xlsx/.csv ...] -o vouchers.json
    python read_table_sources.py 明细.xlsx --sheet 完税明细 -o vouchers.json

设计约束:
  * 列名做同义词归一，容忍「实缴(退)金额」「实缴金额（元）」「金 额」等写法
  * 表头行自动探测，不假定必须在第 1 行
  * 凭证号一律按字符串保留（18 位数字转 float 会精度丢失，这是本项目的头号坑）
  * 缺凭证号时按「填发日期 + 申报类型」合成逻辑凭证，并在 warnings 里记账
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
from collections import OrderedDict
from pathlib import Path

import openpyxl

# ---------- 列名同义词 ----------
SYNONYMS = {
    "voucher_no": ["完税凭证号", "税收完税证明号", "凭证号", "票号", "凭证号码", "no", "编号"],
    "original_no": ["原凭证号", "原始凭证号", "明细序号"],
    "issue_date": ["填发日期", "开具日期", "开票日期", "证明日期"],
    "deposit_date": ["入库日期", "入退库日期", "入(退)库日期", "缴款日期", "实缴日期", "缴库日期"],
    "period_start": ["税款所属期起", "所属期起", "税款所属期起始", "起始日期", "所属期起始"],
    "period_end": ["税款所属期止", "所属期止", "税款所属期截止", "截止日期", "所属期截止"],
    "period": ["税款所属时期", "所属期", "税款所属期"],
    "tax": ["税种", "税种名称", "税目"],
    "item": ["品目名称", "品目", "税目名称", "征收品目"],
    "amount": ["实缴金额", "实缴退金额", "实缴税额", "金额", "税额", "应缴金额", "缴款金额"],
    "declare_type": ["申报类型", "申报方式", "业务类型"],
    "taxpayer": ["纳税人名称", "缴款单位", "单位名称"],
    "taxpayer_id": ["纳税人识别号", "统一社会信用代码", "纳税人识别码"],
    "contract": ["合同名称", "项目名称", "合同"],
    "cross_no": ["跨区域涉税事项报验管理编号", "跨区域报验编号", "报验编号"],
    "tax_office": ["税务机关", "征收机关", "主管税务机关"],
}


def norm_header(s) -> str:
    """表头归一：去空白、括号、标点、全角，转小写。"""
    if s is None:
        return ""
    t = str(s)
    t = re.sub(r"[\s\u3000]+", "", t)
    t = re.sub(r"[（）()【】\[\]〔〕·:：,，。、\-—_/]", "", t)
    t = t.replace("元", "")
    return t.lower()


_NORM_SYN = {k: [norm_header(x) for x in v] for k, v in SYNONYMS.items()}


def match_column(header: str):
    """返回表头对应的标准字段名，匹配不到返回 None。"""
    h = norm_header(header)
    if not h:
        return None
    # 精确优先
    for field, cands in _NORM_SYN.items():
        if h in cands:
            return field
    # 包含匹配（长的候选优先，避免「金额」抢走「实缴金额」）
    best, best_len = None, 0
    for field, cands in _NORM_SYN.items():
        for c in cands:
            if len(c) >= 2 and c in h and len(c) > best_len:
                best, best_len = field, len(c)
    return best


def clean_amount(v):
    """金额清洗：去千分位、货币符号、空格；返回 float 或 None。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    t = re.sub(r"[¥￥,\s\u3000元]", "", str(v))
    t = t.replace("，", "")
    if not t or t in ("-", "--"):
        return None
    try:
        return round(float(t), 2)
    except ValueError:
        return None


def clean_date(v) -> str:
    """日期归一为 YYYY-MM-DD；识别 2026-02-12 / 2026/2/12 / 2026年2月12日 / 20260212。"""
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    t = re.sub(r"[\s\u3000]", "", str(v))
    if not t:
        return ""
    m = re.match(r"^(\d{4})[-/.年]?(\d{1,2})[-/.月]?(\d{1,2})日?$", t)
    if m:
        y, mo, d = m.groups()
        return f"{int(y):04d}-{int(mo):02d}-{int(d):02d}"
    return t


def split_period(text: str):
    """「2026-02-01 至 2026-02-28」→ (起, 止)。"""
    if not text:
        return "", ""
    parts = re.split(r"[至到~～\-－—]{1,}(?=\s*\d{4})", str(text))
    if len(parts) >= 2:
        return clean_date(parts[0]), clean_date(parts[1])
    return clean_date(str(text)), ""


def read_csv_rows(path: Path):
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise RuntimeError(f"{path.name}: 无法识别编码（试过 utf-8/gbk/gb18030）")
    return [list(r) for r in csv.reader(io.StringIO(text))]


def read_xlsx_sheets(path: Path, want_sheet: str | None):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    names = wb.sheetnames
    targets = [want_sheet] if want_sheet else names
    out = []
    for n in targets:
        if n not in names:
            raise RuntimeError(f"{path.name}: 找不到工作表「{n}」，现有：{names}")
        ws = wb[n]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        out.append((n, rows))
    wb.close()
    return out


def locate_header(rows):
    """在前 15 行里找表头行：命中已知字段最多且含金额列的那一行。"""
    best_idx, best_score, best_map = None, 0, {}
    for i, row in enumerate(rows[:15]):
        mapping = {}
        for j, cell in enumerate(row):
            f = match_column(cell)
            if f and f not in mapping:
                mapping[f] = j
        score = len(mapping) + (3 if "amount" in mapping else 0)
        if "amount" in mapping and score > best_score:
            best_idx, best_score, best_map = i, score, mapping
    return best_idx, best_map


def rows_to_records(rows, mapping, source_name: str, warnings: list):
    """按列映射把数据行转成扁平记录。"""
    records = []
    skipped_total = 0
    for r, row in enumerate(rows):
        def get(field):
            j = mapping.get(field)
            if j is None or j >= len(row):
                return None
            return row[j]

        amount = clean_amount(get("amount"))
        tax = (str(get("tax")).strip() if get("tax") is not None else "")
        if amount is None and not tax:
            continue  # 空行 / 说明行
        # 明细行必须能识别出税种。税种为空却带金额的，是「合计 / 小计 / 总计」行，
        # 这类行若当明细读入会让全表金额翻倍——必须剔除并留痕。
        if not tax:
            skipped_total += 1
            continue
        if re.search(r"合\s*计|小\s*计|总\s*计", tax + str(get("item") or "")):
            skipped_total += 1
            continue
        p_start, p_end = split_period(get("period"))
        if not p_start:
            p_start, p_end = clean_date(get("period_start")), clean_date(get("period_end"))
        vno = get("voucher_no")
        vno = re.sub(r"[\s\u3000]", "", str(vno)) if vno not in (None, "") else ""
        rec = {
            "voucher_no": vno,
            "original_no": re.sub(r"[\s\u3000]", "", str(get("original_no") or "")),
            "issue_date": clean_date(get("issue_date")),
            "deposit_date": clean_date(get("deposit_date")),
            "period_start": p_start,
            "period_end": p_end,
            "tax": tax,
            "item": (str(get("item")).strip() if get("item") is not None else ""),
            "amount": amount if amount is not None else 0.0,
            "declare_type": str(get("declare_type") or "").strip(),
            "taxpayer": str(get("taxpayer") or "").strip(),
            "taxpayer_id": str(get("taxpayer_id") or "").strip(),
            "contract": str(get("contract") or "").strip(),
            "cross_no": str(get("cross_no") or "").strip(),
            "tax_office": str(get("tax_office") or "").strip(),
            "source_file": source_name,
            "_row": r + 1,
        }
        if amount is None:
            warnings.append(f"{source_name} 第 {r+1} 行税种「{tax}」金额无法解析，按 0 记入")
        records.append(rec)
    if skipped_total:
        warnings.append(f"{source_name} 跳过 {skipped_total} 行合计/小计行（无税种但有金额）")
    return records


def assemble(records, warnings: list):
    """把明细记录按凭证号归集成 vouchers + taxes。"""
    groups: "OrderedDict[str, list]" = OrderedDict()
    for rec in records:
        key = rec["voucher_no"]
        if not key:
            key = f"@syn-{rec['issue_date'] or '无日期'}-{rec['declare_type'] or '未分类'}"
        groups.setdefault(key, []).append(rec)

    vouchers, taxes = [], []
    synth_count = 0
    for idx, (key, recs) in enumerate(groups.items()):
        head = recs[0]
        if key.startswith("@syn-"):
            synth_count += 1
            voucher_no = f"SYN{idx+1:04d}"
        else:
            voucher_no = key
        vouchers.append({
            "voucher_no": voucher_no,
            "original_no": head["original_no"],
            "issue_date": head["issue_date"],
            "deposit_date": head["deposit_date"],
            "period_start": head["period_start"],
            "period_end": head["period_end"],
            "declare_type": head["declare_type"] or "未标注",
            "total": round(sum(x["amount"] for x in recs), 2),
            "taxpayer": head["taxpayer"],
            "taxpayer_id": head["taxpayer_id"],
            "tax_office": head["tax_office"],
            "contract": head["contract"],
            "cross_no": head["cross_no"],
            "source_zip": "",
            "source_file": head["source_file"],
        })
        for rec in recs:
            taxes.append({
                "voucher_index": idx,
                "voucher_no": voucher_no,
                "tax": rec["tax"] or "未标注税种",
                "item": rec["item"],
                "amount": rec["amount"],
            })
    if synth_count:
        warnings.append(
            f"{synth_count} 组明细缺凭证号，已按「填发日期+申报类型」合成凭证号 SYN0001 起编号，"
            "凭证清单核对时请与纸质凭证对照")
    return vouchers, taxes


def main():
    ap = argparse.ArgumentParser(description="Excel/CSV 完税明细 → vouchers JSON")
    ap.add_argument("files", nargs="+", help="xlsx / xlsm / csv 文件")
    ap.add_argument("-o", "--out", required=True, help="输出 JSON 路径")
    ap.add_argument("--sheet", help="只读指定工作表（默认全部工作表）")
    ap.add_argument("--project", default="", help="项目/合同名称（表内无此列时使用）")
    args = ap.parse_args()

    warnings, all_records = [], []
    for f in args.files:
        p = Path(f)
        if not p.exists():
            sys.exit(f"文件不存在：{p}")
        suffix = p.suffix.lower()
        if suffix == ".xls":
            sys.exit(f"{p.name}: 老式 .xls 不支持，请用 Excel 另存为 .xlsx 后重跑")
        if suffix == ".csv":
            rows = read_csv_rows(p)
            idx, mapping = locate_header(rows)
            if idx is None:
                sys.exit(f"{p.name}: 未探测到表头（需要至少含金额列且表头可识别）")
            recs = rows_to_records(rows[idx + 1:], mapping, p.name, warnings)
        elif suffix in (".xlsx", ".xlsm", ".xltx", ".xltm"):
            for sheet_name, rows in read_xlsx_sheets(p, args.sheet):
                idx, mapping = locate_header(rows)
                if idx is None:
                    warnings.append(f"{p.name}[{sheet_name}] 未探测到表头，跳过")
                    continue
                recs = rows_to_records(rows[idx + 1:], mapping, f"{p.name}#{sheet_name}", warnings)
                missing = {"amount"} - set(mapping)
                if missing:
                    warnings.append(f"{p.name}[{sheet_name}] 缺金额列，已跳过")
                    continue
                all_records.extend(recs)
            continue
        else:
            sys.exit(f"{p.name}: 不支持的格式，只接受 xlsx/xlsm/csv")

        if "amount" not in mapping:
            warnings.append(f"{p.name} 缺金额列，已跳过")
            continue
        all_records.extend(recs)

    if not all_records:
        sys.exit("没有读到任何明细行，请检查表头是否为「税种 / 实缴金额」等可识别列名")

    vouchers, taxes = assemble(all_records, warnings)

    def first(field):
        for rec in all_records:
            if rec.get(field):
                return rec[field]
        return ""

    data = {
        "project": first("contract") or args.project,
        "taxpayer": first("taxpayer"),
        "taxpayer_id": first("taxpayer_id"),
        "cross_no": first("cross_no"),
        "tax_office": first("tax_office"),
        "vouchers": vouchers,
        "taxes": taxes,
        "warnings": warnings,
    }
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")

    total = round(sum(t["amount"] for t in taxes), 2)
    print(f"OK 凭证 {len(vouchers)} 张 / 明细 {len(taxes)} 条 / 合计 {total:,.2f} → {out}")
    for w in warnings:
        print("WARN", w)


if __name__ == "__main__":
    main()
