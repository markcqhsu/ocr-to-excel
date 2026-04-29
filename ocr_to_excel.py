"""
OCR → Excel 測試腳本
用法: python ocr_to_excel.py <圖片路徑或資料夾>
"""
import sys
import os
from pathlib import Path
from paddleocr import PaddleOCR
import openpyxl
from openpyxl.styles import Alignment


def init_ocr():
    return PaddleOCR(use_angle_cls=True, lang="ch", show_log=False)


def ocr_image(ocr, image_path: str) -> list[dict]:
    result = ocr.ocr(image_path, cls=True)
    rows = []
    if not result or not result[0]:
        return rows
    for line in result[0]:
        box, (text, confidence) = line
        rows.append({
            "text": text,
            "confidence": round(confidence, 4),
            "source": Path(image_path).name,
        })
    return rows


def save_to_excel(all_rows: list[dict], output_path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OCR Results"

    headers = ["來源檔案", "辨識文字", "信心值"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for row in all_rows:
        ws.append([row["source"], row["text"], row["confidence"]])

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 10

    wb.save(output_path)
    print(f"已儲存: {output_path}  ({len(all_rows)} 筆)")


def process(target: str, output: str = "output.xlsx"):
    ocr = init_ocr()
    all_rows = []

    p = Path(target)
    if p.is_dir():
        images = list(p.glob("*.png")) + list(p.glob("*.jpg")) + list(p.glob("*.jpeg"))
        print(f"找到 {len(images)} 張圖片")
        for img in sorted(images):
            print(f"  處理: {img.name}")
            all_rows.extend(ocr_image(ocr, str(img)))
    elif p.is_file():
        all_rows.extend(ocr_image(ocr, str(p)))
    else:
        print(f"找不到檔案: {target}")
        sys.exit(1)

    if not all_rows:
        print("沒有辨識到任何文字")
        return

    save_to_excel(all_rows, output)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python ocr_to_excel.py <圖片或資料夾> [輸出.xlsx]")
        sys.exit(1)
    target = sys.argv[1]
    output = sys.argv[2] if len(sys.argv) > 2 else "output.xlsx"
    process(target, output)
