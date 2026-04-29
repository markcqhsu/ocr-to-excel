"""
建立「塑蓋廠各站別不良率紀錄表」空白 Excel 範本
"""
import openpyxl
from openpyxl.styles import (
    Font, Alignment, Border, Side, PatternFill
)
from openpyxl.utils import get_column_letter


def thin():
    return Side(style="thin")


def thick():
    return Side(style="medium")


def border(left=None, right=None, top=None, bottom=None):
    return Border(left=left or thin(), right=right or thin(),
                  top=top or thin(), bottom=bottom or thin())


def create_template(output_path="塑蓋廠不良率紀錄表_範本.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "不良率紀錄"

    # ── 欄寬設定 ──────────────────────────────
    col_widths = {
        "A": 7,   # 日期
        "B": 10,  # 機台編號
        "C": 12,  # 工單號碼
        "D": 18,  # 品名、蓋型
        "E": 10,  # 產量(個)
        "F": 10,  # 不良數(個)
        "G": 10,  # 不良率(%)
        "H": 14,  # 有無添加回收料
        "I": 9,   # 廢蓋(KG)
        "J": 9,   # 廢料(KG)
        "K": 14,  # 可回收麻袋(KG)
        "L": 20,  # 不良原因
    }
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    # ── 行高 ──────────────────────────────────
    for r in range(1, 35):
        ws.row_dimensions[r].height = 20

    # ── Row 1: 副標題左 + 主標題 ──────────────
    ws.row_dimensions[1].height = 26
    ws["A1"] = "切割"
    ws["A1"].font = Font(size=12)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("C1:L1")
    ws["C1"] = "塑蓋廠各站別不良率紀錄表"
    ws["C1"].font = Font(size=16, bold=True)
    ws["C1"].alignment = Alignment(horizontal="center", vertical="center")

    # ── Row 2: 組別 / 班別 / 年份 ────────────
    ws.row_dimensions[2].height = 22
    ws["A2"] = "組別："
    ws["B2"] = ""
    ws["C2"] = "班別："
    ws["D2"] = ""
    ws.merge_cells("F2:L2")
    ws["F2"] = "年份："
    for cell in ["A2", "B2", "C2", "D2", "F2"]:
        ws[cell].font = Font(size=12)
        ws[cell].alignment = Alignment(horizontal="left", vertical="center")

    # ── Row 3: 表頭 ───────────────────────────
    ws.row_dimensions[3].height = 36
    headers = [
        ("A3", "日期"),
        ("B3", "機台\n編號"),
        ("C3", "工單號碼"),
        ("D3", "品名、蓋型"),
        ("E3", "產量\n(個)"),
        ("F3", "不良數\n(個)"),
        ("G3", "不良率\n(%)"),
        ("H3", "有無添加\n回收料"),
        ("I3", "廢蓋\n(KG)"),
        ("J3", "廢料\n(KG)"),
        ("K3", "可回收\n廢蓋(KG)"),
        ("L3", "不良原因"),
    ]
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    for cell_addr, text in headers:
        cell = ws[cell_addr]
        cell.value = text
        cell.font = Font(size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.fill = header_fill
        cell.border = border(left=thick(), right=thick(),
                             top=thick(), bottom=thick())

    # ── Row 4–28: 資料列 (25 列空白) ─────────
    thick_cols = {"A", "D", "H", "L"}
    for row in range(4, 29):
        ws.row_dimensions[row].height = 22
        for col_letter in col_widths.keys():
            cell = ws[f"{col_letter}{row}"]
            cell.alignment = Alignment(horizontal="center", vertical="center")
            l = thick() if col_letter == "A" else thin()
            r = thick() if col_letter == "L" else thin()
            t = thin()
            b = thin()
            cell.border = Border(left=l, right=r, top=t, bottom=b)

    # ── Row 29: 簽名列 ────────────────────────
    ws.row_dimensions[29].height = 26
    ws.merge_cells("A29:C29")
    ws["A29"] = "廠長："
    ws["A29"].font = Font(size=11)
    ws["A29"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("E29:H29")
    ws["E29"] = "副廠："
    ws["E29"].font = Font(size=11)
    ws["E29"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("J29:L29")
    ws["J29"] = "填表人："
    ws["J29"].font = Font(size=11)
    ws["J29"].alignment = Alignment(horizontal="left", vertical="center")

    # 簽名列加上下邊框
    for cell_addr in ["A29", "E29", "J29"]:
        ws[cell_addr].border = Border(bottom=thick())

    wb.save(output_path)
    print(f"範本已建立: {output_path}")


if __name__ == "__main__":
    create_template()
