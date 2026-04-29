import sys
from paddleocr import PaddleOCR

img_path = sys.argv[1] if len(sys.argv) > 1 else "test.jpg"
ocr = PaddleOCR(use_textline_orientation=True, lang="ch")
result = ocr.ocr(img_path)

page = result[0]
# 新版 API: result[0] 是 dict，rec_texts/rec_scores/dt_polys
texts  = page.get("rec_texts", [])
scores = page.get("rec_scores", [])
polys  = page.get("dt_polys", [])

items = []
for text, score, poly in zip(texts, scores, polys):
    x = int(poly[0][0])
    y = int(poly[0][1])
    items.append((y, x, score, text))

items.sort(key=lambda r: r[0])   # 依 y 排序（由上到下）
for y, x, score, text in items:
    print(f"y={y:4d}  x={x:4d}  conf={score:.2f}  [{text}]")
