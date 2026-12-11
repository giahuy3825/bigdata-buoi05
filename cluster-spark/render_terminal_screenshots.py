#!/usr/bin/env python3
"""Render real terminal logs from Buoi 05 into Ubuntu terminal PNG screenshots."""
import os
import textwrap
from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOG_DIR = os.path.join(ROOT, "results_cluster", "logs")
SHOT_DIR = os.path.join(ROOT, "results_cluster", "screenshots")
os.makedirs(SHOT_DIR, exist_ok=True)


def load_font(size=15):
    for path in [
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf",
    ]:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def render_terminal(title, log_file, out_png, max_lines=54):
    src = os.path.join(LOG_DIR, log_file)
    if not os.path.exists(src):
        print(f"Skip missing: {src}")
        return
    with open(src, "r", encoding="utf-8", errors="replace") as f:
        raw_lines = [line.rstrip("\r\n") for line in f]
    wrapped = []
    for line in raw_lines:
        if not line:
            wrapped.append("")
        else:
            wrapped.extend(textwrap.wrap(line, width=106, replace_whitespace=False, drop_whitespace=False) or [""])
    if len(wrapped) > max_lines:
        wrapped = wrapped[: max_lines - 1] + [f"... (xem day du trong {log_file})"]

    font = load_font(15)
    tfont = load_font(14)
    line_h, pad_x, pad_y, header_h, width = 21, 18, 14, 36, 1040
    height = max(300, header_h + pad_y * 2 + line_h * max(len(wrapped), 8))

    img = Image.new("RGB", (width, height), (30, 30, 36))
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, width, header_h], fill=(45, 45, 54))
    draw.ellipse([14, 11, 26, 23], fill=(235, 87, 87))
    draw.ellipse([34, 11, 46, 23], fill=(242, 201, 76))
    draw.ellipse([54, 11, 66, 23], fill=(39, 174, 96))
    draw.text((82, 10), f"sparkuser@spark-master: ~ — {title}", fill=(225, 225, 232), font=tfont)

    y = header_h + pad_y
    for line in wrapped:
        color = (226, 232, 240)
        if line.startswith("$ "):
            color = (110, 231, 183)
        elif line.startswith("### "):
            color = (250, 204, 21)
        draw.text((pad_x, y), line, fill=color, font=font)
        y += line_h

    out_path = os.path.join(SHOT_DIR, out_png)
    img.save(out_path)
    print(f"Rendered {out_path}")


TITLES = {
    "bt01": "BT01 - Doc amazon_metadata.csv, printSchema() va danh gia du lieu thieu",
    "bt02": "BT02 - Thong ke mo ta describe() & summary() cho price va salesRank",
    "bt03": "BT03 - Phan bo lop (Top 10 categories & so luong distinct brand)",
    "bt04": "BT04 - Giam so lop (Top 5 categories) vs toan bo lop",
    "bt05": "BT05 - Khao sat maxDepth (3, 5, 10) cua Decision Tree",
    "bt06": "BT06 - Cac do do phan loai (Accuracy, F1, Precision, Recall)",
    "bt07": "BT07 - Ma tran nham lan rut gon (Decision Tree)",
    "bt08": "BT08 - Khao sat numTrees (10, 20, 50) cua Random Forest",
    "bt09": "BT09 - Chuan hoa dac trung (StandardScaler & Z-score + OneHotEncoder)",
    "bt10": "BT10 - Tinh on dinh cua ket qua voi 3 seed (42, 7, 2024)",
    "bt11": "BT11 - Do anh huong cua Data Leakage & handleInvalid='keep'",
    "bt12": "BT12 - Bai toan nhi phan cho GBTClassifier & 3 mo hinh con lai",
    "bt13": "BT13 - Tinh chinh sieu tham so bang CrossValidator (3-fold)",
    "bt14": "BT14 - featureImportances & loai bo lan luot tung dac trung",
    "bt15": "BT15 - Benchmark thoi gian chay local[*] vs cluster (3 lan)",
    "bt16": "BT16 - Khao sat numTrees = 50 va 100 trong app.py (local)",
    "bt17": "BT17 - Luu va nap lai mo hinh RandomForestClassificationModel",
    "bt18": "BT18 - So sanh 4 mo hinh & ghi nhan loi GBT tren nhan nhieu lop",
    "bt20": "BT20 - Chay toan bo quy trinh tren cum Master-Worker (2 worker)",
    "bt21": "BT21 - Xu ly mat can bang lop voi weightCol trong LogisticRegression",
    "bt22": "BT22 - Dien gia tri khuyet bang Imputer(strategy='median')",
    "bt23": "BT23 - Bai toan hoi quy du doan price (RMSE, MAE, R2)",
    "bt24": "BT24 - Thi nghiem lap lai 5 seed (Mean +/- Std)",
}

if __name__ == "__main__":
    for k, title in TITLES.items():
        render_terminal(title, f"{k}.log", f"{k}_1.png")
