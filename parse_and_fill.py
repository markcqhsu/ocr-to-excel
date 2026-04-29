"""
OCR 辨識 → 解析欄位 → 填入 Excel
用法: python3 parse_and_fill.py <圖片> [輸出.xlsx]
"""
import sys, re
from difflib import SequenceMatcher
from paddleocr import PaddleOCR
from product_names import PRODUCT_NAMES
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ── 欄位 x 範圍（從 header 座標推算）─────────────────────
COL_RANGES = [
    ("日期",            0,   44),
    ("機台編號",        44,  135),
    ("工單號碼",       135,  264),
    ("品名",           264,  418),
    ("產量",           418,  556),
    ("不良數",         556,  674),
    ("不良率",         674,  794),
    ("有無添加回收料", 794,  923),
    ("廢蓋",           923, 1056),
    ("廢料",          1056, 1173),
    ("可回收廢蓋",    1173, 1299),
    ("不良原因",      1299, 9999),
]

SIMPLIFIED_MAP = {
    "蓝": "藍", "盖": "蓋", "过": "過", "无": "無",
    "厂": "廠", "红": "紅", "绿": "綠", "黄": "黃",
}

def fix_machine_no(text: str) -> str:
    """修正 OCR 誤讀的機台編號 → BC+數字"""
    text = text.upper().strip()
    # 允許第二個字是 C/0/O/G（C 常被誤讀為 0 或 O）
    m = re.search(r'B[C0OG](.+)', text)
    if m:
        num_part = m.group(1)
        digit_map = {'O': '0', 'I': '1', 'L': '1', 'B': '6',
                     'S': '5', 'G': '6', 'Z': '2', 'T': '7'}
        digits = ''
        for ch in num_part:
            if ch.isdigit():
                digits += ch
            elif ch in digit_map:
                digits += digit_map[ch]
        if digits:
            return f'BC{int(digits):02d}'
    return text

def fix_rate(text: str) -> str:
    """修正不良率格式"""
    text = text.strip().rstrip(".")
    num = re.sub(r"[^0-9.]", "", text)
    if not num:
        return text
    if "." not in num and len(num) >= 3:
        num = num[0] + "." + num[1:]
    # 不良率超過 1% 視為 OCR 雜訊：移除開頭多餘數字
    try:
        if float(num) > 1.0:
            num2 = num[1:]
            if num2 and float(num2) <= 1.0:
                num = num2
    except ValueError:
        pass
    # 補齊開頭的 0（例如 .07 → 0.07）
    if num.startswith("."):
        num = "0" + num
    return num + "%"

def fix_numeric(text: str) -> str:
    """修正數字欄位的常見 OCR 誤讀"""
    text = text.strip()
    # 中文「一」或單一 / \ 視為 1
    if text in ("一", "—", "/", "\\", "|"):
        return "1"
    # 數字中的 ) 常被誤讀為 2（e.g. 6)1000 → 621000）
    text = re.sub(r'(?<=\d)\)(?=\d)', '2', text)
    text = text.rstrip(".")
    return text

def fix_simplified(text: str) -> str:
    for s, t in SIMPLIFIED_MAP.items():
        text = text.replace(s, t)
    return text

def match_product_name(text: str, threshold: float = 0.55) -> tuple[str, bool]:
    """
    對照品名表做模糊比對。
    回傳 (matched_name, was_corrected)
    若最高相似度 < threshold，保留原文並標記低信心。
    """
    text_clean = fix_simplified(text)
    best_score, best_name = 0.0, text_clean
    for candidate in PRODUCT_NAMES:
        score = SequenceMatcher(None, text_clean, candidate).ratio()
        if score > best_score:
            best_score, best_name = score, candidate
    if best_score >= threshold:
        return best_name, (best_name != text_clean)
    return text_clean, False

def assign_col(x: int) -> str:
    for name, lo, hi in COL_RANGES:
        if lo <= x < hi:
            return name
    return "不良原因"

def run_ocr(img_path: str):
    ocr = PaddleOCR(use_textline_orientation=True, lang="ch")
    result = ocr.ocr(img_path)
    page = result[0]
    texts  = page.get("rec_texts", [])
    scores = page.get("rec_scores", [])
    polys  = page.get("dt_polys", [])
    items = []
    for text, score, poly in zip(texts, scores, polys):
        x = int(poly[0][0])
        y = int(poly[0][1])
        items.append({"y": y, "x": x, "text": text, "score": score})
    return sorted(items, key=lambda r: r["y"])

def group_rows(items, gap=30):
    """依 y 座標分群，gap 內的視為同一列"""
    if not items:
        return []
    rows, cur_y, cur = [], items[0]["y"], [items[0]]
    for item in items[1:]:
        if item["y"] - cur_y > gap:
            rows.append(cur)
            cur = []
            cur_y = item["y"]
        cur.append(item)
        cur_y = item["y"]
    if cur:
        rows.append(cur)
    return rows

def extract_header(items):
    info = {}
    for item in items:
        t = item["text"]
        m = re.search(r"組別[：:]\s*(\S+)", t)
        if m: info["組別"] = m.group(1)
        m = re.search(r"班別[：:]\s*(\S+)", t)
        if m: info["班別"] = m.group(1)
        m = re.search(r"年份[：:]\s*(\d+)", t)
        if m: info["年份"] = m.group(1)
        m = re.search(r"填表人[：:]\s*(\S+)", t)
        if m: info["填表人"] = m.group(1)
    return info

def parse_rows(items):
    # 找 header 行和 footer 行 y 位置
    header_y = None
    footer_y = 9999
    for item in items:
        if "日期" in item["text"] and "機台" not in item["text"] and header_y is None:
            header_y = item["y"]
        if "廠長" in item["text"] or "副廠" in item["text"]:
            footer_y = min(footer_y, item["y"])

    if header_y is None:
        return []

    # 只保留資料區域的 items
    data_items = [i for i in items
                  if i["y"] > header_y + 20 and i["y"] < footer_y - 5]

    grouped = group_rows(data_items, gap=30)

    data_rows = []
    for grp in grouped:
        row = {}
        low_conf_cols = []

        for item in grp:
            col = assign_col(item["x"])
            text = item["text"].strip()
            score = item["score"]

            # 工單號碼欄若包含空白，可能合併了品名
            if col == "工單號碼" and " " in text:
                parts = text.split(" ", 1)
                text_wo = parts[0]
                text_pn = parts[1]
                row["工單號碼"] = text_wo
                if "品名" not in row:
                    row["品名"] = text_pn
                if score < 0.7:
                    low_conf_cols += ["工單號碼", "品名"]
                continue

            if col in row:
                row[col] = row[col] + " " + text
            else:
                row[col] = text

            if score < 0.7:
                low_conf_cols.append(col)

        row["_low_conf"] = low_conf_cols

        # 後處理
        if "機台編號" in row:
            row["機台編號"] = fix_machine_no(row["機台編號"])
        if "不良率" in row:
            row["不良率"] = fix_rate(row["不良率"])
        if "品名" in row:
            matched, corrected = match_product_name(row["品名"])
            row["品名"] = matched
            # 若是模糊比對修正過的，標記低信心讓使用者確認
            if corrected and "品名" not in row["_low_conf"]:
                row["_low_conf"].append("品名")
        for num_col in ("產量", "不良數", "廢蓋", "廢料", "可回收廢蓋", "不良原因"):
            if num_col in row:
                row[num_col] = fix_numeric(row[num_col])
        if "日期" in row:
            d = row["日期"]
            # "38" → "3/8"
            if re.fullmatch(r"\d{2}", d):
                row["日期"] = f"{d[0]}/{d[1]}"

        # 至少要有一個有意義欄位
        meaningful = [k for k in row if not k.startswith("_")]
        if meaningful:
            data_rows.append(row)

    return data_rows


def thin():
    return Side(style="thin")

def thick():
    return Side(style="medium")

YELLOW      = PatternFill("solid", fgColor="FFFF99")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")

COL_KEYS   = ["日期","機台編號","工單號碼","品名","產量","不良數","不良率",
               "有無添加回收料","廢蓋","廢料","可回收廢蓋","不良原因"]
COL_WIDTHS = [7, 10, 12, 20, 11, 11, 11, 15, 9, 9, 14, 20]

def save_excel(header_info: dict, data_rows: list, output_path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "不良率紀錄"

    for i, (_, w) in enumerate(zip(COL_KEYS, COL_WIDTHS), 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── Row 1: 標題 ──────────────────────────────
    ws.row_dimensions[1].height = 26
    ws["A1"] = "切割"
    ws["A1"].font = Font(size=12)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("C1:L1")
    ws["C1"] = "塑蓋廠各站別不良率紀錄表"
    ws["C1"].font = Font(size=16, bold=True)
    ws["C1"].alignment = Alignment(horizontal="center", vertical="center")

    # ── Row 2: 組別/班別/年份 ─────────────────────
    ws.row_dimensions[2].height = 22
    ws["A2"] = f'組別：{header_info.get("組別","")}'
    ws["C2"] = f'班別：{header_info.get("班別","")}'
    ws.merge_cells("F2:L2")
    ws["F2"] = f'年份：{header_info.get("年份","")}'
    for cell in ["A2", "C2", "F2"]:
        ws[cell].font = Font(size=12)
        ws[cell].alignment = Alignment(horizontal="left", vertical="center")

    # ── Row 3: 表頭 ───────────────────────────────
    ws.row_dimensions[3].height = 36
    header_labels = ["日期","機台\n編號","工單號碼","品名、蓋型",
                     "產量\n(個)","不良數\n(個)","不良率\n(%)",
                     "有無添加\n回收料","廢蓋\n(KG)","廢料\n(KG)",
                     "可回收\n廢蓋(KG)","不良原因"]
    for col_i, label in enumerate(header_labels, 1):
        cell = ws.cell(row=3, column=col_i, value=label)
        cell.font = Font(size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.fill = HEADER_FILL
        cell.border = Border(left=thick(), right=thick(),
                             top=thick(), bottom=thick())

    # ── Row 4+: 資料 ──────────────────────────────
    for r_i, row in enumerate(data_rows, 4):
        ws.row_dimensions[r_i].height = 22
        low_conf = row.get("_low_conf", [])
        for c_i, key in enumerate(COL_KEYS, 1):
            val = row.get(key, "")
            cell = ws.cell(row=r_i, column=c_i, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(
                left=thick() if c_i == 1 else thin(),
                right=thick() if c_i == 12 else thin(),
                top=thin(), bottom=thin()
            )
            if key in low_conf:
                cell.fill = YELLOW

    # ── 簽名列 ───────────────────────────────────
    sign_row = len(data_rows) + 5
    ws.row_dimensions[sign_row].height = 26
    ws.merge_cells(f"A{sign_row}:C{sign_row}")
    ws[f"A{sign_row}"] = "廠長："
    ws.merge_cells(f"E{sign_row}:H{sign_row}")
    ws[f"E{sign_row}"] = "副廠："
    ws.merge_cells(f"J{sign_row}:L{sign_row}")
    ws[f"J{sign_row}"] = f'填表人：{header_info.get("填表人","")}'
    for addr in [f"A{sign_row}", f"E{sign_row}", f"J{sign_row}"]:
        ws[addr].font = Font(size=11)
        ws[addr].alignment = Alignment(horizontal="left", vertical="center")
        ws[addr].border = Border(bottom=thick())

    wb.save(output_path)
    print(f"已儲存: {output_path}  ({len(data_rows)} 列資料)")
    if any(row.get("_low_conf") for row in data_rows):
        print("⚠  黃色儲存格為低信心值，請人工確認")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python3 parse_and_fill.py <圖片> [輸出.xlsx]")
        sys.exit(1)
    img_path = sys.argv[1]
    output   = sys.argv[2] if len(sys.argv) > 2 else "output.xlsx"

    print("執行 OCR...")
    items = run_ocr(img_path)
    header_info = extract_header(items)
    data_rows   = parse_rows(items)

    print(f"\n解析結果（{len(data_rows)} 列）：")
    for r in data_rows:
        clean = {k: v for k, v in r.items() if not k.startswith("_")}
        print(f"  {clean}")

    save_excel(header_info, data_rows, output)
