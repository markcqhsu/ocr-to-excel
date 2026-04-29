import os, io, re, tempfile
from difflib import SequenceMatcher
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from paddleocr import PaddleOCR
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from product_names import PRODUCT_NAMES

app = Flask(__name__)
CORS(app)

_ocr = None
def get_ocr():
    global _ocr
    if _ocr is None:
        _ocr = PaddleOCR(use_textline_orientation=True, lang="ch")
    return _ocr

# ── 欄位 x 範圍 ────────────────────────────────────────────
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

def fix_machine_no(text):
    text = text.upper().strip()
    m = re.search(r'B[C0OG](.+)', text)
    if m:
        digit_map = {'O':'0','I':'1','L':'1','B':'6','S':'5','G':'6','Z':'2','T':'7'}
        digits = ''.join(digit_map.get(c, c) for c in m.group(1) if c.isdigit() or c in digit_map)
        if digits:
            return f'BC{int(digits):02d}'
    return text

def fix_rate(text):
    text = text.strip().rstrip(".")
    num = re.sub(r"[^0-9.]", "", text)
    if not num:
        return text
    if "." not in num and len(num) >= 3:
        num = num[0] + "." + num[1:]
    try:
        if float(num) > 1.0:
            num2 = num[1:]
            if num2 and float(num2) <= 1.0:
                num = num2
    except ValueError:
        pass
    if num.startswith("."):
        num = "0" + num
    return num + "%"

def fix_numeric(text):
    text = text.strip()
    if text in ("一", "—", "/", "\\", "|"):
        return "1"
    text = re.sub(r'(?<=\d)\)(?=\d)', '2', text)
    return text.rstrip(".")

def fix_simplified(text):
    for s, t in SIMPLIFIED_MAP.items():
        text = text.replace(s, t)
    return text

def match_product_name(text, threshold=0.55):
    text_clean = fix_simplified(text)
    best_score, best_name = 0.0, text_clean
    for candidate in PRODUCT_NAMES:
        score = SequenceMatcher(None, text_clean, candidate).ratio()
        if score > best_score:
            best_score, best_name = score, candidate
    corrected = best_score >= threshold and best_name != text_clean
    return (best_name if best_score >= threshold else text_clean), corrected

def assign_col(x):
    for name, lo, hi in COL_RANGES:
        if lo <= x < hi:
            return name
    return "不良原因"

def run_ocr(img_path):
    ocr = get_ocr()
    result = ocr.ocr(img_path)
    page = result[0]
    items = []
    for text, score, poly in zip(page.get("rec_texts",[]), page.get("rec_scores",[]), page.get("dt_polys",[])):
        items.append({"y": int(poly[0][1]), "x": int(poly[0][0]), "text": text, "score": score})
    return sorted(items, key=lambda r: r["y"])

def group_rows(items, gap=30):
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
        for key, pat in [("組別", r"組別[：:]\s*(\S+)"),
                         ("班別", r"班別[：:]\s*(\S+)"),
                         ("年份", r"年份[：:]\s*(\d+)"),
                         ("填表人", r"填表人[：:]\s*(\S+)")]:
            m = re.search(pat, t)
            if m:
                info[key] = m.group(1)
    return info

def parse_rows(items):
    header_y, footer_y = None, 9999
    for item in items:
        if "日期" in item["text"] and header_y is None:
            header_y = item["y"]
        if "廠長" in item["text"] or "副廠" in item["text"]:
            footer_y = min(footer_y, item["y"])
    if header_y is None:
        return []

    data_items = [i for i in items if header_y + 20 < i["y"] < footer_y - 5]
    data_rows = []

    for grp in group_rows(data_items, gap=30):
        row = {}
        low_conf = []
        for item in grp:
            col = assign_col(item["x"])
            text = item["text"].strip()
            if col == "工單號碼" and " " in text:
                parts = text.split(" ", 1)
                row["工單號碼"] = parts[0]
                if "品名" not in row:
                    row["品名"] = parts[1]
                continue
            row[col] = (row[col] + " " + text) if col in row else text
            if item["score"] < 0.7:
                low_conf.append(col)

        if "機台編號" in row:
            row["機台編號"] = fix_machine_no(row["機台編號"])
        if "不良率" in row:
            row["不良率"] = fix_rate(row["不良率"])
        if "品名" in row:
            matched, corrected = match_product_name(row["品名"])
            row["品名"] = matched
            if corrected and "品名" not in low_conf:
                low_conf.append("品名")
        if "日期" in row:
            d = row["日期"]
            if re.fullmatch(r"\d{2}", d):
                row["日期"] = f"{d[0]}/{d[1]}"
        for num_col in ("產量","不良數","廢蓋","廢料","可回收廢蓋","不良原因"):
            if num_col in row:
                row[num_col] = fix_numeric(row[num_col])

        row["_low_conf"] = low_conf
        if any(k for k in row if not k.startswith("_")):
            data_rows.append(row)

    return data_rows

# ── Excel 產生 ─────────────────────────────────────────────
COL_KEYS   = ["日期","機台編號","工單號碼","品名","產量","不良數","不良率",
              "有無添加回收料","廢蓋","廢料","可回收廢蓋","不良原因"]
COL_WIDTHS = [7, 10, 12, 20, 11, 11, 11, 15, 9, 9, 14, 20]

def thin():  return Side(style="thin")
def thick(): return Side(style="medium")
YELLOW      = PatternFill("solid", fgColor="FFFF99")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")

def build_excel(header_info, data_rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "不良率紀錄"

    for i, w in enumerate(COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.row_dimensions[1].height = 26
    ws["A1"] = "切割"
    ws["A1"].font = Font(size=12)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("C1:L1")
    ws["C1"] = "塑蓋廠各站別不良率紀錄表"
    ws["C1"].font = Font(size=16, bold=True)
    ws["C1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[2].height = 22
    ws["A2"] = f'組別：{header_info.get("組別","")}'
    ws["C2"] = f'班別：{header_info.get("班別","")}'
    ws.merge_cells("F2:L2")
    ws["F2"] = f'年份：{header_info.get("年份","")}'
    for cell in ["A2","C2","F2"]:
        ws[cell].font = Font(size=12)
        ws[cell].alignment = Alignment(horizontal="left", vertical="center")

    ws.row_dimensions[3].height = 36
    header_labels = ["日期","機台\n編號","工單號碼","品名、蓋型",
                     "產量\n(個)","不良數\n(個)","不良率\n(%)",
                     "有無添加\n回收料","廢蓋\n(KG)","廢料\n(KG)",
                     "可回收\n廢蓋(KG)","不良原因"]
    for col_i, label in enumerate(header_labels, 1):
        cell = ws.cell(row=3, column=col_i, value=label)
        cell.font = Font(size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.fill = HEADER_FILL
        cell.border = Border(left=thick(), right=thick(), top=thick(), bottom=thick())

    for r_i, row in enumerate(data_rows, 4):
        ws.row_dimensions[r_i].height = 22
        low_conf = row.get("_low_conf", [])
        for c_i, key in enumerate(COL_KEYS, 1):
            cell = ws.cell(row=r_i, column=c_i, value=row.get(key, ""))
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(
                left=thick() if c_i == 1 else thin(),
                right=thick() if c_i == 12 else thin(),
                top=thin(), bottom=thin()
            )
            if key in low_conf:
                cell.fill = YELLOW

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

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ── API 路由 ───────────────────────────────────────────────
@app.route("/health")
def health():
    return jsonify({"status": "ok"})

@app.route("/ocr", methods=["POST"])
def ocr_endpoint():
    if "image" not in request.files:
        return jsonify({"error": "請上傳圖片"}), 400

    file = request.files["image"]
    suffix = os.path.splitext(file.filename)[1] or ".jpg"

    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
        file.save(tmp.name)
        tmp_path = tmp.name

    try:
        items       = run_ocr(tmp_path)
        header_info = extract_header(items)
        data_rows   = parse_rows(items)
        excel_buf   = build_excel(header_info, data_rows)
    finally:
        os.unlink(tmp_path)

    return send_file(
        excel_buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="不良率紀錄.xlsx"
    )

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)
