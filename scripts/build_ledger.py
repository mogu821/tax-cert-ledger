# -*- coding: utf-8 -*-
"""由 parse_tax_certificates.py 输出的 JSON 生成预缴税款台账 xlsx。

用法:
    python3 build_ledger.py vouchers.json -o 预缴税款台账.xlsx
"""
import argparse
import json
from datetime import date
from pathlib import Path

try:
    import openpyxl
except ImportError:
    import subprocess
    import sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl>=3.1.0"])
    import openpyxl

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

FIXED_TAXES = ["增值税", "城市维护建设税", "教育费附加", "地方教育附加", "企业所得税"]
SURTAXES = {"增值税", "城市维护建设税", "教育费附加", "地方教育附加"}


def xl_color(css_hex):
    value = css_hex.removeprefix("#").upper()
    if len(value) != 6:
        raise ValueError(f"Expected #RRGGBB, got: {css_hex}")
    return "FF" + value


XL_TITLE = xl_color("#2F5597")
XL_HEADER = xl_color("#4472C4")
XL_WHITE = xl_color("#FFFFFF")
XL_LIGHT = xl_color("#D9E2F3")
XL_LIGHTER = xl_color("#F4F7FC")
XL_BORDER = xl_color("#B4C6E7")
XL_TEXT = xl_color("#1A1A1A")
XL_WARN_BG = xl_color("#FFC7CE")
XL_WARN_FG = xl_color("#9C0006")
XL_OK_BG = xl_color("#C6EFCE")
XL_OK_FG = xl_color("#006100")

THIN = Side(style="thin", color=XL_BORDER)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
F_TITLE = Font(name="微软雅黑", size=14, bold=True, color=XL_WHITE)
F_HEAD = Font(name="微软雅黑", size=10, bold=True, color=XL_WHITE)
F_BODY = Font(name="微软雅黑", size=10, color=XL_TEXT)
F_BOLD = Font(name="微软雅黑", size=10, bold=True, color=XL_TEXT)
FILL_HEAD = PatternFill("solid", fgColor=XL_HEADER)
FILL_TITLE = PatternFill("solid", fgColor=XL_TITLE)
FILL_LIGHT = PatternFill("solid", fgColor=XL_LIGHT)
FILL_ALT = PatternFill("solid", fgColor=XL_LIGHTER)
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
FMT_MONEY = '¥#,##0.00'
FMT_DATE = 'yyyy-mm-dd'


def d(value):
    return date.fromisoformat(value) if value else None


def tax_class(tax):
    return tax if tax in FIXED_TAXES else "其他税费"


def build(data, output):
    vouchers = data["vouchers"]
    taxes = data["taxes"]
    project = data.get("project") or "工程项目"
    taxpayer = data.get("taxpayer", "")
    taxpayer_id = data.get("taxpayer_id", "")
    cross_no = data.get("cross_no", "")
    tax_office = data.get("tax_office", "")

    tax_cols = [t for t in FIXED_TAXES if any(x["tax"] == t for x in taxes)]
    if any(x["tax"] not in FIXED_TAXES for x in taxes):
        tax_cols.append("其他税费")
    if not tax_cols:
        tax_cols = FIXED_TAXES[:]

    D_START = 2
    D_END = 1 + len(taxes)
    V_START = 2
    V_END = 1 + len(vouchers)
    V_TOTAL = V_END + 1

    wb = Workbook()
    wb.properties.title = project + "预缴税款台账"
    wb.properties.subject = project + "预缴税款完税凭证台账"
    wb.properties.creator = "WorkBuddy"

    # ---------- 税费汇总 ----------
    s = wb.active
    s.title = "税费汇总"
    last_col = 2 + len(tax_cols) + 3
    last_letter = get_column_letter(last_col)
    s.merge_cells(f"A1:{last_letter}1")
    s["A1"] = project + " 预缴税款汇总台账"
    s["A1"].font = F_TITLE
    s["A1"].fill = FILL_TITLE
    s["A1"].alignment = AL_CENTER
    s.row_dimensions[1].height = 30

    heads = ["缴款日期", "税款所属期"] + tax_cols + ["增值税及附加小计", "税费合计", "凭证张数"]
    for c, h in enumerate(heads, 1):
        cell = s.cell(2, c, h)
        cell.font = F_HEAD; cell.fill = FILL_HEAD; cell.alignment = AL_CENTER; cell.border = BORDER

    batches = []
    for v in vouchers:
        key = v["issue_date"]
        if key not in [b[0] for b in batches]:
            batches.append((key, v["period_start"], v["period_end"]))
    batches.sort()

    S_START = 3
    S_END = S_START + len(batches) - 1
    S_TOTAL = S_END + 1

    for i, (issue, pstart, pend) in enumerate(batches):
        r = S_START + i
        label = f"{int(pstart[5:7])}月" if pstart[:4] == pend[:4] else f"{pstart[:7]}~{pend[:7]}"
        s.cell(r, 1, d(issue)).number_format = FMT_DATE
        s.cell(r, 2, label)
        for j, tax in enumerate(tax_cols):
            c = 3 + j
            s.cell(r, c, f'=SUMIFS(完税明细!$L${D_START}:$L${D_END},'
                          f'完税明细!$B${D_START}:$B${D_END},$A{r},'
                          f'完税明细!$R${D_START}:$R${D_END},{get_column_letter(c)}$2)')
        subtotal_col = 3 + len(tax_cols)
        surtax_letters = [get_column_letter(3 + tax_cols.index(t)) for t in tax_cols if t in SURTAXES]
        surtax_expr = "+".join(f"{L}{r}" for L in surtax_letters) if surtax_letters else "0"
        s.cell(r, subtotal_col, f"={surtax_expr}")
        s.cell(r, subtotal_col + 1, f"=SUM(C{r}:{get_column_letter(subtotal_col-1)}{r})")
        s.cell(r, subtotal_col + 2, f'=COUNTIF(凭证清单!$B${V_START}:$B${V_END},$A{r})')
        for c in range(1, last_col + 1):
            cell = s.cell(r, c)
            cell.font = F_BODY; cell.border = BORDER
            cell.alignment = AL_CENTER if c in (1, 2, last_col) else AL_RIGHT
            if 3 <= c <= subtotal_col + 1:
                cell.number_format = FMT_MONEY
            if i % 2 == 1:
                cell.fill = FILL_ALT

    s.cell(S_TOTAL, 1, "合计")
    for c in range(3, last_col + 1):
        L = get_column_letter(c)
        s.cell(S_TOTAL, c, f"=SUM({L}{S_START}:{L}{S_END})")
    for c in range(1, last_col + 1):
        cell = s.cell(S_TOTAL, c)
        cell.font = F_HEAD; cell.fill = FILL_HEAD; cell.border = BORDER
        cell.alignment = AL_CENTER if c in (1, 2, last_col) else AL_RIGHT
        if 3 <= c <= subtotal_col + 1:
            cell.number_format = FMT_MONEY

    chk = S_TOTAL + 2
    total_col_letter = get_column_letter(subtotal_col + 1)
    s.cell(chk, 1, "台账合计（元）");      s.cell(chk, 2, f"={total_col_letter}{S_TOTAL}")
    s.cell(chk + 1, 1, "凭证清单合计（元）"); s.cell(chk + 1, 2, f"=SUM(凭证清单!E{V_START}:E{V_END})")
    s.cell(chk + 2, 1, "差额（应为0）");   s.cell(chk + 2, 2, f"=B{chk}-B{chk+1}")
    s.cell(chk, 3, "汇总数据全部引用明细表，并与完税凭证逐张核对")
    for r in (chk, chk + 1, chk + 2):
        s.cell(r, 1).font = F_BOLD; s.cell(r, 1).fill = FILL_LIGHT; s.cell(r, 1).border = BORDER
        s.cell(r, 2).font = F_BODY; s.cell(r, 2).border = BORDER
        s.cell(r, 2).number_format = FMT_MONEY; s.cell(r, 2).alignment = AL_RIGHT
        s.merge_cells(start_row=r, start_column=3, end_row=r, end_column=min(6, last_col))
        s.cell(r, 3).font = F_BODY; s.cell(r, 3).alignment = AL_LEFT
    s.cell(chk + 2, 2).font = F_BOLD
    s.conditional_formatting.add(f"B{chk+2}", CellIsRule(operator="notEqual", formula=["0"],
        fill=PatternFill("solid", fgColor=XL_WARN_BG), font=Font(color=XL_WARN_FG, bold=True)))
    s.conditional_formatting.add(f"B{chk+2}", CellIsRule(operator="equal", formula=["0"],
        fill=PatternFill("solid", fgColor=XL_OK_BG), font=Font(color=XL_OK_FG, bold=True)))

    for i, w in enumerate([15, 14] + [16] * len(tax_cols) + [19, 16, 11], 1):
        s.column_dimensions[get_column_letter(i)].width = w
    s.freeze_panes = "C3"
    s.sheet_view.showGridLines = False
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = 1
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.print_title_rows = "1:2"
    s.print_area = f"A1:{last_letter}{chk+2}"

    # ---------- 完税明细 ----------
    det = wb.create_sheet("完税明细")
    dheads = ["序号", "填发日期", "入库日期", "所属期起", "所属期止", "完税凭证号", "原凭证号",
              "纳税人名称", "纳税人识别号", "税种", "品目名称", "实缴金额（元）", "申报类型",
              "合同名称", "跨区域报验编号", "来源文件", "凭证序号", "税费归类"]
    for c, h in enumerate(dheads, 1):
        cell = det.cell(1, c, h)
        cell.font = F_HEAD; cell.fill = FILL_HEAD; cell.alignment = AL_CENTER; cell.border = BORDER
    det.row_dimensions[1].height = 32

    for i, t in enumerate(taxes):
        r = D_START + i
        v = vouchers[t["voucher_index"]]
        vals = [i + 1, d(v["issue_date"]), d(v["deposit_date"]), d(v["period_start"]), d(v["period_end"]),
                v["voucher_no"], v["original_no"], taxpayer, taxpayer_id, t["tax"], t["item"],
                t["amount"], v["declare_type"], v.get("contract") or project, cross_no,
                v["source_file"], t["voucher_index"] + 1, tax_class(t["tax"])]
        for c, val in enumerate(vals, 1):
            cell = det.cell(r, c, val)
            cell.font = F_BODY; cell.border = BORDER
            cell.alignment = AL_CENTER if c in (1, 2, 3, 4, 5, 10, 13, 17, 18) else (AL_RIGHT if c == 12 else AL_LEFT)
            if c in (2, 3, 4, 5):
                cell.number_format = FMT_DATE
            if c == 12:
                cell.number_format = FMT_MONEY
            if i % 2 == 1:
                cell.fill = FILL_ALT
        det.row_dimensions[r].height = 26

    for i, w in enumerate([7, 13, 13, 13, 13, 21, 21, 30, 22, 17, 22, 17, 15, 24, 26, 24, 11, 13], 1):
        det.column_dimensions[get_column_letter(i)].width = w
    det.auto_filter.ref = f"A1:R{D_END}"
    det.freeze_panes = "C2"
    det.sheet_view.showGridLines = False
    det.page_setup.orientation = "landscape"
    det.page_setup.fitToWidth = 1
    det.sheet_properties.pageSetUpPr.fitToPage = True
    det.print_title_rows = "1:1"

    # ---------- 凭证清单 ----------
    vsh = wb.create_sheet("凭证清单")
    vheads = ["凭证序号", "填发日期", "完税凭证号", "原凭证号", "凭证金额（元）", "明细合计（元）",
              "差额（元）", "申报类型", "税务机关", "来源压缩包", "来源文件"]
    for c, h in enumerate(vheads, 1):
        cell = vsh.cell(1, c, h)
        cell.font = F_HEAD; cell.fill = FILL_HEAD; cell.alignment = AL_CENTER; cell.border = BORDER

    for i, v in enumerate(vouchers):
        r = V_START + i
        vals = [i + 1, d(v["issue_date"]), v["voucher_no"], v["original_no"], v["total"],
                f'=SUMIF(完税明细!$Q${D_START}:$Q${D_END},$A{r},完税明细!$L${D_START}:$L${D_END})',
                f'=E{r}-F{r}', v["declare_type"], v.get("tax_office") or tax_office,
                v.get("source_zip", ""), v["source_file"]]
        for c, val in enumerate(vals, 1):
            cell = vsh.cell(r, c, val)
            cell.font = F_BODY; cell.border = BORDER
            cell.alignment = AL_CENTER if c in (1, 2, 3, 4, 8) else (AL_RIGHT if c in (5, 6, 7) else AL_LEFT)
            if c == 2:
                cell.number_format = FMT_DATE
            if c in (5, 6, 7):
                cell.number_format = FMT_MONEY
            if i % 2 == 1:
                cell.fill = FILL_ALT
        vsh.row_dimensions[r].height = 26

    vsh.cell(V_TOTAL, 1, "合计")
    vsh.cell(V_TOTAL, 5, f"=SUM(E{V_START}:E{V_END})")
    vsh.cell(V_TOTAL, 6, f"=SUM(F{V_START}:F{V_END})")
    vsh.cell(V_TOTAL, 7, f"=E{V_TOTAL}-F{V_TOTAL}")
    for c in range(1, 12):
        cell = vsh.cell(V_TOTAL, c)
        cell.font = F_HEAD; cell.fill = FILL_HEAD; cell.border = BORDER
        cell.alignment = AL_CENTER if c in (1, 2, 3, 4, 8) else (AL_RIGHT if c in (5, 6, 7) else AL_LEFT)
        if c in (5, 6, 7):
            cell.number_format = FMT_MONEY
    vsh.conditional_formatting.add(f"G{V_START}:G{V_TOTAL}", CellIsRule(operator="notEqual", formula=["0"],
        fill=PatternFill("solid", fgColor=XL_WARN_BG), font=Font(color=XL_WARN_FG, bold=True)))

    for i, w in enumerate([11, 13, 21, 21, 17, 17, 14, 15, 28, 34, 24], 1):
        vsh.column_dimensions[get_column_letter(i)].width = w
    vsh.freeze_panes = "C2"
    vsh.auto_filter.ref = f"A1:K{V_END}"
    vsh.sheet_view.showGridLines = False
    vsh.page_setup.orientation = "landscape"
    vsh.page_setup.fitToWidth = 1
    vsh.sheet_properties.pageSetUpPr.fitToPage = True
    vsh.print_title_rows = "1:1"

    out = Path(output)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(json.dumps({
        "output": str(out),
        "sheets": wb.sheetnames,
        "tax_rows": len(taxes),
        "vouchers": len(vouchers),
        "batches": len(batches),
        "tax_columns": tax_cols,
    }, ensure_ascii=False))


def main():
    ap = argparse.ArgumentParser(description="JSON → 预缴税款台账 xlsx")
    ap.add_argument("input", help="parse_tax_certificates.py 输出的 JSON")
    ap.add_argument("-o", "--output", required=True, help="输出 xlsx 路径")
    args = ap.parse_args()
    data = json.loads(Path(args.input).read_text(encoding="utf-8"))
    build(data, args.output)


if __name__ == "__main__":
    main()
