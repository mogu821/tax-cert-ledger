#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""处理没有文字层的扫描件：扫描版 PDF 渲染成图片，图片直接登记，输出待识别清单。

为什么需要这一步：workbuddy-pdf 只能读 PDF 的文字层。扫描件、手机拍照的图片里
没有文字层，必须先转成图片，再由具备视觉能力的模型逐张读取字段。

用法:
    # 扫描版 PDF → 逐页 PNG + 清单
    python prepare_scan_sources.py 扫描件.pdf 照片目录/ -o work/scan_manifest.json

    # 只登记图片、不渲染
    python prepare_scan_sources.py *.jpg -o work/scan_manifest.json

输出:
    scan_manifest.json  待识别图片清单（含来源、建议的 md 骨架路径）
    每张图片对应的 .md 骨架（由视觉模型填写后交给 parse_tax_certificates.py）

依赖: workbuddy-pdf CLI（Path 由 --pdf-tool 指定或自动探测），Pillow（仅用于探测图片尺寸）
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

IMG_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}

MD_TEMPLATE = """No● {voucher_no}
填发日期： {issue_date} 税务机关： {tax_office}
纳税人识别号 {taxpayer_id} 纳税人名称 {taxpayer}
原凭证号 税种 品目名称 税款所属时期 入(退)库日期 实缴(退)金额
{rows}
金额合计 （大写）人民币… ¥{total}
备注: {declare_type} ... 跨区域涉税事项报验管理编号：{cross_no};合同名称：{contract}
"""

ROW_TEMPLATE = "{original_no} {tax} {item} {period_start} 至 {period_end} {deposit_date} {amount}"


def find_pdf_tool(explicit: str | None) -> Path | None:
    if explicit:
        p = Path(explicit)
        return p if p.exists() else None
    candidates = [
        Path(os.environ.get("WORKBUDDY_PDF_TOOL", "")) if os.environ.get("WORKBUDDY_PDF_TOOL") else None,
        Path.home() / "AppData/Local/Programs/WorkBuddy/resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-pdf/scripts/run.sh",
        Path("/Applications/WorkBuddy.app/Contents/Resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-pdf/scripts/run.sh"),
    ]
    for c in candidates:
        if c and c.exists():
            return c
    return None


def pdf_has_text_layer(pdf: Path) -> tuple[bool, str]:
    """粗略判断 PDF 是否含文字层：用 pdftotext 不可靠，这里交给调用方传 --force-scan。

    返回 (是否有文字层, 说明)。实现为保守策略：交由上层决定，此处只报告大小。
    """
    return True, f"{pdf.stat().st_size} bytes"


def render_pdf(pdf: Path, out_dir: Path, tool: Path) -> tuple[list[Path], str]:
    """返回 (页图列表, 失败原因)。工具不支持渲染时给出可操作的降级指引。"""
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = ["sh", str(tool), str(pdf), str(out_dir), "--format", "png"]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    pages = sorted(p for p in out_dir.iterdir() if p.suffix.lower() in IMG_EXT) if out_dir.exists() else []
    if proc.returncode != 0 or not pages:
        detail = (proc.stderr or proc.stdout or "").strip().splitlines()
        detail = detail[-1] if detail else "无输出"
        return [], (
            f"PDF 页渲染不可用（{detail}）。这不是 PDF 加密，而是当前 workbuddy-pdf "
            "缺少渲染依赖。请改用任一方式把该页变成图片后重跑："
            "① PDF 阅读器中「另存为图片/截图」；② 打印为图片；"
            "③ 手机拍照或用系统截图工具截取页面。纯图片输入本脚本可直接接收。")
    return pages, ""


def collect_images(target: Path):
    if target.is_dir():
        return sorted(p for p in target.iterdir() if p.suffix.lower() in IMG_EXT)
    if target.suffix.lower() in IMG_EXT:
        return [target]
    return []


def img_size(p: Path):
    try:
        from PIL import Image
        with Image.open(p) as im:
            return list(im.size)
    except Exception:
        return None


def main():
    ap = argparse.ArgumentParser(description="扫描件/图片 → 待视觉识别清单")
    ap.add_argument("targets", nargs="+", help="扫描版 PDF、图片或图片目录")
    ap.add_argument("-o", "--out", required=True, help="输出 scan_manifest.json 路径")
    ap.add_argument("--workdir", help="渲染与 md 骨架存放目录（默认与清单同目录）")
    ap.add_argument("--pdf-tool", help="workbuddy-pdf 的 run.sh 路径")
    ap.add_argument("--force-scan", action="store_true",
                    help="即使 PDF 有文字层也强制渲染（用于文字层乱码的扫描件）")
    args = ap.parse_args()

    out = Path(args.out)
    workdir = Path(args.workdir) if args.workdir else out.parent
    workdir.mkdir(parents=True, exist_ok=True)
    tool = find_pdf_tool(args.pdf_tool)

    items, warnings = [], []
    for t in args.targets:
        p = Path(t)
        if not p.exists():
            warnings.append(f"路径不存在：{p}")
            continue
        if p.suffix.lower() == ".pdf":
            if tool is None:
                warnings.append(f"{p.name}: 未找到 workbuddy-pdf 工具，无法渲染；请用 --pdf-tool 指定 run.sh")
                continue
            render_dir = workdir / f"{p.stem}_pages"
            pages, why = render_pdf(p, render_dir, tool)
            if why:
                warnings.append(f"{p.name}: {why}")
                continue
            for i, img in enumerate(pages, 1):
                md = workdir / f"{p.stem}_p{i}.md"
                items.append({
                    "image": str(img),
                    "source": p.name,
                    "page": i,
                    "size": img_size(img),
                    "md_skeleton": str(md),
                    "status": "pending",
                })
        else:
            for img in collect_images(p):
                md = workdir / f"{img.stem}.md"
                items.append({
                    "image": str(img),
                    "source": img.name,
                    "page": 0,
                    "size": img_size(img),
                    "md_skeleton": str(md),
                    "status": "pending",
                })
            if not collect_images(p):
                warnings.append(f"{p.name}: 不是 PDF 也不是可识别的图片格式")

    if not items:
        Path(args.out).write_text(json.dumps({"items": [], "warnings": warnings}, ensure_ascii=False, indent=1), encoding="utf-8")
        sys.exit("没有可识别的扫描件或图片：" + "；".join(warnings))

    # 为每张图写一份 md 骨架，视觉模型按凭证原文格式填写后即可直接喂给解析脚本
    for it in items:
        Path(it["md_skeleton"]).write_text(
            "<!-- 视觉识别草稿：按完税证明原文逐字填写，勿改字段顺序 -->\n" + MD_TEMPLATE,
            encoding="utf-8")

    data = {
        "items": items,
        "warnings": warnings,
        "next_step": [
            "1. 对每张 image 使用视觉能力逐字读出凭证（凭证号/日期/税种/品目/所属期/金额/备注）",
            "2. 按 md_skeleton 的字段顺序写入文本，保留原始凭证号（18 位数字勿转为数值）",
            "3. 全部识别完后：python scripts/parse_tax_certificates.py *.md -o vouchers.json",
            "4. 识别不确定的字段在 md 里留原样并在 warnings 中标注，不要猜",
        ],
    }
    out.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"OK 待识别 {len(items)} 张 → {out}")
    for it in items:
        print(" IMG", it["image"])
    for w in warnings:
        print("WARN", w)


if __name__ == "__main__":
    main()
