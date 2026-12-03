#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""合并多个通道产出的 vouchers JSON（PDF / 表格 / 图片），重编凭证序号。

不同通道各自解析时 voucher_index 都从 0 开始，直接拼接会让明细指错凭证，
所以必须统一重编号——本脚本的唯一职责就是这件事，外加重复凭证检测。

用法:
    python merge_vouchers.py a.json b.json c.json -o merged.json
    python merge_vouchers.py a.json b.json -o merged.json --dedupe   # 按凭证号去重
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def load(path: Path):
    d = json.loads(path.read_text(encoding="utf-8"))
    return d


def main():
    ap = argparse.ArgumentParser(description="合并多个 vouchers JSON")
    ap.add_argument("files", nargs="+")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--dedupe", action="store_true",
                    help="凭证号重复时只保留第一份（默认保留全部并告警）")
    args = ap.parse_args()

    warnings, vouchers, taxes = [], [], []
    meta = {"project": "", "taxpayer": "", "taxpayer_id": "", "cross_no": "", "tax_office": ""}
    seen = {}

    for f in args.files:
        p = Path(f)
        if not p.exists():
            sys.exit(f"文件不存在：{p}")
        d = load(p)
        if not d.get("vouchers"):
            warnings.append(f"{p.name} 无凭证数据，跳过")
            continue
        warnings.extend(f"{p.name}: {w}" for w in d.get("warnings", []))
        for k in meta:
            if not meta[k] and d.get(k):
                meta[k] = d[k]

        local_index = {}
        for v in d["vouchers"]:
            vno = str(v.get("voucher_no", ""))
            if not vno:
                warnings.append(f"{p.name} 存在无凭证号的凭证，已按顺序补号")
                vno = f"EMPTY{len(vouchers)+1:04d}"
                v["voucher_no"] = vno
            if vno in seen:
                if args.dedupe:
                    warnings.append(f"凭证 {vno} 在 {seen[vno]} 与 {p.name} 重复，已按 --dedupe 丢弃后者")
                    local_index[v["voucher_no"]] = None
                    continue
                warnings.append(f"凭证 {vno} 在 {seen[vno]} 与 {p.name} 中重复出现，已保留两份，请人工确认")
            seen.setdefault(vno, p.name)
            local_index[v["voucher_no"]] = len(vouchers)
            vouchers.append(v)

        # 明细按原 voucher_index 重新挂到全局序号
        src_vouchers = d["vouchers"]
        for t in d.get("taxes", []):
            oi = t.get("voucher_index")
            if oi is None or oi >= len(src_vouchers):
                warnings.append(f"{p.name} 明细「{t.get('tax')}」缺少有效凭证序号，已按凭证号挂接")
                gi = local_index.get(str(t.get("voucher_no")))
            else:
                gi = local_index.get(str(src_vouchers[oi].get("voucher_no")))
            if gi is None:
                warnings.append(f"{p.name} 明细「{t.get('tax')}」无法挂接凭证，已丢弃")
                continue
            t["voucher_index"] = gi
            taxes.append(t)

    if not vouchers:
        sys.exit("合并后没有任何凭证，检查输入文件")

    # 重算凭证金额并校验与明细是否一致
    for gi, v in enumerate(vouchers):
        s = round(sum(t["amount"] for t in taxes if t["voucher_index"] == gi), 2)
        old = v.get("total")
        if old is not None and abs(float(old) - s) > 0.01:
            warnings.append(
                f"凭证 {v['voucher_no']} 原合计 {float(old):,.2f} 与明细归集 {s:,.2f} 不一致，已按明细重算")
        v["total"] = s

    data = dict(meta)
    data.update({"vouchers": vouchers, "taxes": taxes, "warnings": warnings})
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    total = round(sum(t["amount"] for t in taxes), 2)
    print(f"OK 合并 {len(vouchers)} 张凭证 / {len(taxes)} 条明细 / 合计 {total:,.2f} → {out}")
    for w in warnings:
        print("WARN", w)


if __name__ == "__main__":
    main()
