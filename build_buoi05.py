#!/usr/bin/env python3
"""Distribute real CI logs, scripts & screenshots into BT01..BT25 of Buoi 05 and build baocao.docx."""
import glob
import os
import shutil
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(ROOT, "results_cluster", "logs")
SHOT_DIR = os.path.join(ROOT, "results_cluster", "screenshots")
SCRIPTS_DIR = os.path.join(ROOT, "cluster-spark", "scripts")

EXERCISES = [
    {
        "id": "BT01",
        "title": "Bài tập 1. Đọc dữ liệu và đánh giá dữ liệu thiếu",
        "yeu_cau": "Đọc tệp amazon_metadata.csv ở chế độ local, in schema bằng printSchema(), đếm số dòng trước/sau na.drop(), tính tỷ lệ bị loại và nhận xét.",
        "cach_lam": "Tải bộ dữ liệu thật Amazon Product Metadata (Software — 26,790 bản ghi JSON từ UCSD), chuyển sang CSV giữ các dòng thiếu price/salesRank (25,647 dòng gồm cả bản ghi thiếu) và bản sạch (4,007 dòng). Đọc bằng PySpark ở chế độ local[*], gọi printSchema() và na.drop().",
        "ket_qua": "Trước na.drop() có 25,647 dòng; sau na.drop() còn 4,007 dòng — đã loại bỏ 21,640 dòng (84.38%) chủ yếu do thiếu giá bán (price) hoặc salesRank trong metadata Amazon 2018.",
        "tables": [{
            "headers": ["Chỉ tiêu", "Giá trị đo thực tế"],
            "rows": [
                ["Tổng bản ghi JSON gốc (meta_Software.json.gz)", "26,790 bản ghi"],
                ["Số dòng CSV trước na.drop()", "25,647 dòng"],
                ["Số dòng sạch sau na.drop()", "4,007 dòng"],
                ["Số dòng bị loại / Tỷ lệ", "21,640 dòng (84.38%)"],
            ],
        }],
        "nhan_xet": "Việc dùng na.drop() loại bỏ tới 84.38% dữ liệu làm giảm mạnh kích thước tập huấn luyện và có thể gây thiên lệch chọn mẫu nếu các sản phẩm cũ/ngừng bán thường thiếu trường price. Phương án điền khuyết (Imputer) sẽ được đối chứng ở BT22.",
        "images": [("bt01_1.png", "Hình 1.1: Schema và kết quả đếm số dòng trước/sau na.drop()")],
    },
    {
        "id": "BT02",
        "title": "Bài tập 2. Thống kê mô tả",
        "yeu_cau": "Thống kê mô tả cho price và salesRank bằng describe() và summary(), kiểm tra giá trị bất thường (âm, 0, quá lớn).",
        "cach_lam": "Ép kiểu price và salesRank sang double trên 4,007 dòng sạch, gọi df.select('price','salesRank').describe().show() và .summary().show(), đồng thời lọc kiểm tra giá trị <= 0 hoặc price > 1000.",
        "ket_qua": "price có min = $0.01, trung vị (50%) = $19.95, trung bình = $46.02, độ lệch chuẩn = $125.92, max = $3,175.58 (có 9 sản phẩm giá > $1,000, không có giá <= 0). salesRank có min = 30, trung vị = 14,724, max = 15,187,646.",
        "tables": [{
            "headers": ["Thống kê", "price ($)", "salesRank"],
            "rows": [
                ["count", "4,007", "4,007"],
                ["mean ± stddev", "46.02 ± 125.92", "79,385.58 ± 597,677.61"],
                ["min / 25% / 50% / 75%", "0.01 / 10.48 / 19.95 / 39.99", "30 / 5,688 / 14,724 / 30,383"],
                ["max & bất thường", "3,175.58 (0 dòng <= 0; 9 dòng > 1000)", "15,187,646 (0 dòng <= 0)"],
            ],
        }],
        "nhan_xet": "Cả hai cột đều lệch phải rất mạnh (mean lớn hơn nhiều so với median) và chênh lệch thang đo tới hàng trăm nghìn lần. Các giá trị ngoại lai (phần mềm doanh nghiệp giá > $1,000, salesRank > 15 triệu) sẽ ảnh hưởng mạnh đến mô hình tuyến tính nếu không chuẩn hóa.",
        "images": [("bt02_1.png", "Hình 2.1: Kết quả describe(), summary() và kiểm tra bất thường cho price, salesRank")],
    },
    {
        "id": "BT03",
        "title": "Bài tập 3. Phân bố lớp",
        "yeu_cau": "Đếm số giá trị khác nhau của categories và brand; liệt kê Top 10 categories phổ biến nhất và nhận xét mất cân bằng lớp.",
        "cach_lam": "Dùng distinct().count() trên cột categories và brand, sau đó dùng groupBy('categories').count().orderBy(desc('count')).limit(10).",
        "ket_qua": "Có 24 danh mục (categories) và 908 thương hiệu (brand) trong 4,007 sản phẩm. Lớp lớn nhất là Children's (713 mẫu, 17.8%), Digital Software (642, 16.0%), Education & Reference (454, 11.3%); nhiều lớp nhỏ chỉ có vài chục mẫu.",
        "tables": [{
            "headers": ["Hạng", "Danh mục (categories)", "Số lượng", "Tỷ lệ (%)"],
            "rows": [
                ["1", "Children's", "713", "17.79%"],
                ["2", "Digital Software", "642", "16.02%"],
                ["3", "Education & Reference", "454", "11.33%"],
                ["4", "Business & Office", "402", "10.03%"],
                ["5", "Lifestyle & Hobbies", "362", "9.03%"],
                ["6", "Utilities", "241", "6.01%"],
                ["7", "Operating Systems", "165", "4.12%"],
                ["8", "Antivirus & Security", "160", "3.99%"],
                ["9", "Education &amp; Reference", "147", "3.67%"],
                ["10", "Music", "121", "3.02%"],
            ],
        }],
        "nhan_xet": "Dữ liệu mất cân bằng rõ rệt: Top 5 lớp đã chiếm 64.2% toàn bộ dữ liệu (2,573/4,007 mẫu), trong khi 14 lớp ngoài Top 10 chỉ chiếm ~15%. Đáng chú ý còn phát hiện nhiễu HTML ('Education &amp; Reference' tách riêng khỏi 'Education & Reference') — minh chứng thực tế cho tầm quan trọng của bước làm sạch chuỗi trước khi gắn nhãn.",
        "images": [("bt03_1.png", "Hình 3.1: Phân bố Top 10 categories và số lượng giá trị distinct của categories & brand")],
    },
    {
        "id": "BT04",
        "title": "Bài tập 4. Giảm số lớp",
        "yeu_cau": "Giữ lại 5 giá trị categories phổ biến nhất, tạo lại nhãn bằng StringIndexer, chia lại train/test (seed=42) và chạy Decision Tree, so sánh với trường hợp dùng toàn bộ 24 lớp.",
        "cach_lam": "Lọc df bằng isin(top5_list), chia randomSplit([0.8, 0.2], seed=42), fit Pipeline trên tập train rồi huấn luyện DecisionTreeClassifier.",
        "ket_qua": "Khi giảm từ 24 lớp xuống Top 5 lớp, Accuracy của Decision Tree tăng vọt từ 0.3149 lên 0.4675 (+0.1526).",
        "tables": [{
            "headers": ["Cấu hình bài toán", "Số lớp", "Train / Test", "Decision Tree Accuracy"],
            "rows": [
                ["Toàn bộ danh mục", "24 lớp", "3,264 / 743", "0.3149"],
                ["Top 5 danh mục phổ biến nhất", "5 lớp", "2,111 / 462", "0.4675 (+0.1526)"],
            ],
        }],
        "nhan_xet": "Giảm số lớp từ 24 xuống 5 giúp giảm mạnh độ khó phân tách (xác suất đoán ngẫu nhiên tăng từ 4.2% lên 20%) và loại bỏ các lớp hiếm quá ít mẫu để cây học ranh giới.",
        "images": [("bt04_1.png", "Hình 4.1: So sánh Decision Tree trên 24 lớp vs Top 5 lớp")],
    },
    {
        "id": "BT05",
        "title": "Bài tập 5. Khảo sát maxDepth",
        "yeu_cau": "Khảo sát maxDepth ∈ {3, 5, 10} của Decision Tree, ghi accuracy trên cả tập train và tập test, nhận xét hiện tượng overfitting.",
        "cach_lam": "Huấn luyện lần lượt 3 mô hình DecisionTreeClassifier (seed=42, maxBins=821) với maxDepth = 3, 5, 10 và đánh giá trên cả train và test.",
        "ket_qua": "Khi tăng maxDepth từ 3 → 5 → 10, Test Accuracy tăng từ 0.2719 → 0.3149 → 0.4186, nhưng khoảng cách (Train - Test) cũng tăng vọt từ +0.0124 lên +0.1433.",
        "tables": [{
            "headers": ["maxDepth", "Train Accuracy", "Test Accuracy", "Chênh lệch (Train - Test)"],
            "rows": [
                ["3", "0.2843", "0.2719", "+0.0124"],
                ["5 (mặc định)", "0.3548", "0.3149", "+0.0398"],
                ["10", "0.5619", "0.4186", "+0.1433"],
            ],
        }],
        "nhan_xet": "Ở maxDepth=3 mô hình hơi underfit (cả train và test đều thấp); ở maxDepth=10 Test Accuracy đạt cao nhất (0.4186) nhưng dấu hiệu overfitting đã xuất hiện rõ rệt (Train 0.5619 cao hơn Test tới 14.33 điểm phần trăm) do cây bắt đầu ghi nhớ các nhánh thương hiệu cụ thể trên tập train.",
        "images": [("bt05_1.png", "Hình 5.1: Bảng khảo sát maxDepth (3, 5, 10) của Decision Tree")],
    },
    {
        "id": "BT06",
        "title": "Bài tập 6. Các độ đo phân loại khác",
        "yeu_cau": "Ngoài accuracy, tính thêm f1, weightedPrecision và weightedRecall cho Decision Tree và Random Forest.",
        "cach_lam": "Dùng MulticlassClassificationEvaluator đổi metricName lần lượt thành accuracy, f1, weightedPrecision, weightedRecall trên pred_dt và pred_rf.",
        "ket_qua": "Random Forest đạt Accuracy (0.3271) và F1 (0.2588) cao hơn Decision Tree (0.3149 và 0.2509), trong khi Decision Tree có WeightedPrecision nhỉnh hơn (0.3377 vs 0.2994).",
        "tables": [{
            "headers": ["Mô hình", "Accuracy", "F1 (weighted)", "WeightedPrecision", "WeightedRecall"],
            "rows": [
                ["Decision Tree", "0.3149", "0.2509", "0.3377", "0.3149"],
                ["Random Forest (numTrees=20)", "0.3271", "0.2588", "0.2994", "0.3271"],
            ],
        }],
        "nhan_xet": "Chỉ số F1 (~0.25–0.26) thấp hơn đáng kể so với Accuracy (~0.31–0.33) cho thấy cả hai mô hình dự đoán tốt ở các lớp đa số nhưng bỏ sót nhiều ở các lớp thiểu số (WeightedRecall bằng Accuracy theo định nghĩa trung bình có trọng số theo kích thước lớp).",
        "images": [("bt06_1.png", "Hình 6.1: So sánh 4 độ đo phân loại giữa Decision Tree và Random Forest")],
    },
    {
        "id": "BT07",
        "title": "Bài tập 7. Ma trận nhầm lẫn",
        "yeu_cau": "Lập ma trận nhầm lẫn rút gọn cho Decision Tree, chỉ ra cặp lớp nhầm lẫn nhiều nhất và nêu giả thuyết giải thích.",
        "cach_lam": "Chạy pred_dt.groupBy('label','prediction').count().orderBy('label','prediction').show(40) và lọc các cặp (label != prediction) sắp xếp giảm dần.",
        "ket_qua": "Cặp nhầm nhiều nhất là label 4.0 (Lifestyle & Hobbies) bị dự đoán nhầm thành 0.0 (Children's) với 38 mẫu, tiếp theo là 1.0 (Digital Software) → 0.0 (37 mẫu) và 2.0 (Education & Reference) → 0.0 (29 mẫu).",
        "tables": [{
            "headers": ["Nhãn thật (label)", "Nhãn dự đoán (prediction)", "Số mẫu nhầm"],
            "rows": [
                ["4.0 (Lifestyle & Hobbies)", "0.0 (Children's)", "38"],
                ["1.0 (Digital Software)", "0.0 (Children's)", "37"],
                ["2.0 (Education & Reference)", "0.0 (Children's)", "29"],
                ["3.0 (Business & Office)", "0.0 (Children's)", "26"],
                ["4.0 (Lifestyle & Hobbies)", "1.0 (Digital Software)", "23"],
            ],
        }],
        "nhan_xet": "Giả thuyết: Lớp 0.0 (Children's) và 1.0 (Digital Software) chiếm tỷ trọng mẫu lớn nhất trong tập train, đồng thời chỉ với 3 đặc trưng (price, salesRank, brandIndex) các sản phẩm phần mềm phổ thông giá rẻ ($10–$30) giữa Children's, Education và Lifestyle có miền giá và thứ hạng chồng lấn mạnh nên cây quyết định nghiêng về dự đoán lớp đa số.",
        "images": [("bt07_1.png", "Hình 7.1: Ma trận nhầm lẫn rút gọn và Top 5 cặp lớp nhầm lẫn nhiều nhất")],
    },
    {
        "id": "BT08",
        "title": "Bài tập 8. Khảo sát numTrees",
        "yeu_cau": "Khảo sát numTrees ∈ {10, 20, 50} của Random Forest, đo thời gian huấn luyện bằng time.time() và nhận xét.",
        "cach_lam": "Chạy vòng lặp RandomForestClassifier(numTrees=nt, maxBins=821, seed=42) cho nt ∈ {10, 20, 50} trên cùng tập train đã cache.",
        "ket_qua": "Thời gian huấn luyện tăng gần tuyến tính theo số cây (1.09s → 1.90s → 4.35s), trong khi Accuracy đạt 0.3271 ở 10–20 cây và hơi giảm nhẹ còn 0.3176 ở 50 cây (với maxDepth mặc định = 5).",
        "tables": [{
            "headers": ["numTrees", "Test Accuracy", "Thời gian huấn luyện (giây)"],
            "rows": [
                ["10", "0.3271", "1.09 s"],
                ["20", "0.3271", "1.90 s"],
                ["50", "0.3176", "4.35 s"],
            ],
        }],
        "nhan_xet": "Khi chỉ có 3 đặc trưng và độ sâu cây bị giới hạn ở maxDepth=5, việc tăng số cây vượt quá 20 không cải thiện độ chính xác mà chỉ làm tăng thời gian tính toán gấp ~2.3 lần. Muốn tăng accuracy cần tăng đồng thời maxDepth (như kết quả BT13).",
        "images": [("bt08_1.png", "Hình 8.1: Kết quả khảo sát numTrees (10, 20, 50) của Random Forest")],
    },
    {
        "id": "BT09",
        "title": "Bài tập 9. Chuẩn hóa đặc trưng cho Logistic Regression",
        "yeu_cau": "Thêm StandardScaler(withStd=True, withMean=False), so sánh Logistic Regression trước/sau chuẩn hóa (và mở rộng với Pipeline Z-score + OneHotEncoder), giải thích vì sao chuẩn hóa quan trọng với LR hơn mô hình cây.",
        "cach_lam": "Huấn luyện LogisticRegression(maxIter=50) trên 3 cấu hình: (1) features gốc, (2) scaledFeatures từ StandardScaler, (3) Pipeline đầy đủ mục C.3 (5) gồm StandardScaler(withMean=True, withStd=True) cho cột số + OneHotEncoder cho brandIndex.",
        "ket_qua": "LR trên features gốc và scaledFeatures (vẫn coi brandIndex là số) đều đạt 0.2382 sau 50 vòng lặp; nhưng khi dùng Pipeline đầy đủ (Z-score + OneHotEncoder), Accuracy tăng vọt lên **0.5989** (+36.07 điểm phần trăm) — vượt xa cả Random Forest!",
        "tables": [{
            "headers": ["Cấu hình Logistic Regression (maxIter=50)", "Test Accuracy", "Số vòng lặp hội tụ"],
            "rows": [
                ["LR trên features gốc (chưa chuẩn hóa)", "0.2382", "50"],
                ["LR trên scaledFeatures (StandardScaler)", "0.2382", "50"],
                ["LR Pipeline đầy đủ (Z-score + OneHotEncoder)", "0.5989", "50"],
            ],
        }],
        "nhan_xet": "Mô hình cây chỉ so sánh ngưỡng từng cột độc lập nên bất biến với thang đo. Ngược lại, Logistic Regression tối ưu hàm mất mát bằng gradient/L-BFGS theo tổ hợp tuyến tính các đặc trưng: nếu không chuẩn hóa, salesRank (hàng triệu) áp đảo price (hàng chục); đặc biệt nếu không mã hóa OneHotEncoder, brandIndex bị hiểu nhầm là biến số có thứ tự tuyến tính làm giảm accuracy thảm hại (0.2382 vs 0.5989).",
        "images": [("bt09_1.png", "Hình 9.1: So sánh Logistic Regression trước/sau StandardScaler và Pipeline Z-score + OneHotEncoder")],
    },
    {
        "id": "BT10",
        "title": "Bài tập 10. Tính ổn định của kết quả",
        "yeu_cau": "Chia dữ liệu bằng randomSplit([0.8, 0.2]) với 3 seed khác nhau (42, 7, 2024), huấn luyện Random Forest (numTrees=20), ghi nhận độ dao động và khuyến nghị.",
        "cach_lam": "Lặp qua 3 seed {42, 7, 2024}, mỗi lần fit mới Pipeline tiền xử lý trên tập train rồi huấn luyện RandomForestClassifier(numTrees=20, seed=sd).",
        "ket_qua": "Accuracy dao động từ 0.3271 (seed=42) đến 0.3684 (seed=2024), trung bình 0.3436 ± 0.0219 (biên độ 4.13 điểm phần trăm).",
        "tables": [{
            "headers": ["Seed", "Số dòng Train", "Số dòng Test", "Test Accuracy"],
            "rows": [
                ["42", "3,264", "743", "0.3271"],
                ["7", "3,223", "784", "0.3355"],
                ["2024", "3,190", "817", "0.3684"],
                ["Trung bình ± Độ lệch chuẩn", "—", "—", "0.3436 ± 0.0219"],
            ],
        }],
        "nhan_xet": "Với tập dữ liệu chỉ ~4,007 dòng và 24 lớp, chỉ cần đổi seed chia train/test đã làm accuracy lệch hơn 4%. Khuyến nghị: luôn cố định seed để tái lập được, đồng thời báo cáo trung bình ± độ lệch chuẩn qua nhiều lần chia (hoặc k-fold cross-validation) thay vì báo cáo 1 lần chạy đơn lẻ.",
        "images": [("bt10_1.png", "Hình 10.1: Độ ổn định của Random Forest qua 3 seed (42, 7, 2024)")],
    },
    {
        "id": "BT11",
        "title": "Bài tập 11. Đo ảnh hưởng của rò rỉ thông tin khi tiền xử lý (Nâng cao)",
        "yeu_cau": "Đối chứng (a) cách sai: fit tiền xử lý trên toàn bộ df rồi mới chia train/test; (b) cách đúng: chia trước rồi fit Pipeline gộp trên train; (c) đếm số dòng test có brand chưa gặp ở train và giải thích handleInvalid='keep'; (d) so sánh accuracy.",
        "cach_lam": "Chạy song song cả hai kịch bản với cùng seed=42 và RandomForest(numTrees=20); dùng left_anti join giữa test_df và train_df trên cột brand để đếm thương hiệu lạ.",
        "ket_qua": "Cách sai cho Accuracy = 0.3297 cao hơn cách đúng = 0.3271 (+0.0027). Tập test có 93/743 dòng (12.52%) mang thương hiệu chưa từng xuất hiện trong tập train; handleInvalid='keep' đã gom tất cả vào chỉ số dự phòng brandIndex = 820.",
        "tables": [{
            "headers": ["Phương pháp tiền xử lý", "Test Accuracy", "Ghi chú kỹ thuật"],
            "rows": [
                ["(a) Cách sai (fit trên toàn bộ df → mới split)", "0.3297", "Từ điển StringIndexer đã biết trước 93 mẫu brand của tập test"],
                ["(b) Cách đúng (split trước → fit Pipeline trên train)", "0.3271", "93/743 dòng test (12.52%) có brand mới → gán brandIndex = 820"],
                ["Chênh lệch (Sai − Đúng)", "+0.0027", "Cách sai gây ảo giác kết quả đẹp hơn thực tế triển khai"],
            ],
        }],
        "nhan_xet": "Khi fit trên toàn bộ dữ liệu, bước StringIndexer đã biết trước danh sách brand và tần suất phân bố của tập test (rò rỉ dữ liệu). Trong thực tế triển khai, sản phẩm mới sẽ có thương hiệu chưa từng gặp (chiếm tới 12.52% ở đây), nên chỉ có cách dùng Pipeline fit riêng trên tập train kèm handleInvalid='keep' mới phản ánh đúng hiệu năng thực.",
        "images": [("bt11_1.png", "Hình 11.1: Thí nghiệm đối chứng Data Leakage và thống kê brand chưa gặp trên tập test")],
    },
    {
        "id": "BT12",
        "title": "Bài tập 12. Bài toán nhị phân cho GBTClassifier (Nâng cao)",
        "yeu_cau": "Tính trung vị price bằng approxQuantile, tạo nhãn nhị phân (price >= median), bỏ cột price khỏi features, huấn luyện cả 4 mô hình (DT, RF, LR, GBT) và đánh giá bằng areaUnderROC và accuracy.",
        "cach_lam": "Tính trung vị price trên tập train bằng approxQuantile('price', [0.5], 0.001) → median = $19.95, gán nhãn 1.0/0.0, chỉ dùng features = [salesRank, brandIndex], đánh giá cả 4 mô hình.",
        "ket_qua": "**GBTClassifier đạt hiệu năng cao nhất** với Accuracy = **0.7820** và AUC = **0.8017**, vượt qua Random Forest (0.7429 / 0.7807), Decision Tree (0.7039 / 0.6690) và Logistic Regression (0.5168 / 0.5293).",
        "tables": [{
            "headers": ["Mô hình (nhãn nhị phân price >= $19.95)", "Accuracy", "AreaUnderROC (AUC)"],
            "rows": [
                ["Decision Tree", "0.7039", "0.6690"],
                ["Random Forest (numTrees=20)", "0.7429", "0.7807"],
                ["Logistic Regression", "0.5168", "0.5293"],
                ["GBTClassifier (maxIter=10)", "0.7820", "0.8017"],
            ],
        }],
        "nhan_xet": "Trên bài toán phân loại nhị phân, GBTClassifier phát huy tối đa sức mạnh của kỹ thuật boosting (ghép nối tiếp các cây sửa sai cho cây trước), đạt AUC > 0.80. Việc loại bỏ cột price khỏi features là bắt buộc để tránh rò rỉ nhãn (nếu giữ lại, mọi mô hình sẽ đạt 100% một cách vô nghĩa).",
        "images": [("bt12_1.png", "Hình 12.1: So sánh 4 mô hình trên bài toán nhị phân cho GBTClassifier")],
    },
    {
        "id": "BT13",
        "title": "Bài tập 13. Tinh chỉnh siêu tham số bằng kiểm định chéo (Nâng cao)",
        "yeu_cau": "Dùng ParamGridBuilder cho RandomForestClassifier (numTrees ∈ {20, 50}, maxDepth ∈ {5, 10}) với CrossValidator(numFolds=3). In bestModel, avgMetrics, test accuracy và thời gian chạy.",
        "cach_lam": "Cấu hình ParamGridBuilder với 4 tổ hợp × 3 fold = 12 lần huấn luyện (+ 1 lần refit mô hình tốt nhất trên toàn tập train) và đo tổng thời gian chạy.",
        "ket_qua": "Tổ hợp tốt nhất là **numTrees = 50, maxDepth = 10** (3-fold CV accuracy = 0.4755, Test Accuracy = **0.4697** — tăng +0.1426 so với cấu hình mặc định!), tổng thời gian chạy 207.10 giây.",
        "tables": [{
            "headers": ["Tổ hợp siêu tham số", "3-Fold CV avgMetric (Accuracy)"],
            "rows": [
                ["numTrees=20, maxDepth=5", "0.3515"],
                ["numTrees=20, maxDepth=10", "0.4578"],
                ["numTrees=50, maxDepth=5", "0.3478"],
                ["numTrees=50, maxDepth=10 (TỐT NHẤT)", "0.4755 (Test Accuracy = 0.4697)"],
            ],
        }],
        "nhan_xet": "Kiểm định chéo giúp tìm ra đúng tham số quyết định (maxDepth=10 cải thiện vượt bậc so với maxDepth=5), nhưng chi phí tính toán rất lớn (207.10s so với ~4.3s khi fit đơn lẻ, tức đắt gấp ~48 lần do phải huấn luyện 13 mô hình với maxBins=821).",
        "images": [("bt13_1.png", "Hình 13.1: Kết quả tinh chỉnh siêu tham số Random Forest bằng 3-fold CrossValidator")],
    },
    {
        "id": "BT14",
        "title": "Bài tập 14. Mức độ quan trọng của đặc trưng (Nâng cao)",
        "yeu_cau": "In model_rf.featureImportances, lần lượt loại từng đặc trưng rồi huấn luyện lại để đo thay đổi accuracy, thảo luận về brandIndex và phương án thay thế.",
        "cach_lam": "Trích xuất featureImportances từ model_rf, sau đó loại lần lượt price, salesRank và brandIndex khỏi VectorAssembler rồi huấn luyện lại RandomForest(numTrees=20, seed=42).",
        "ket_qua": "Trọng số quan trọng: brandIndex = 0.6213, price = 0.2706, salesRank = 0.1081. Khi loại bỏ brandIndex, accuracy giảm mạnh nhất (-0.0390, từ 0.3271 xuống 0.2880).",
        "tables": [{
            "headers": ["Tập đặc trưng", "Test Accuracy", "Chênh lệch so với đầy đủ"],
            "rows": [
                ["Đầy đủ (price, salesRank, brandIndex)", "0.3271", "+0.0000"],
                ["Bỏ price (chỉ salesRank, brandIndex)", "0.3109", "-0.0162"],
                ["Bỏ salesRank (chỉ price, brandIndex)", "0.3096", "-0.0175"],
                ["Bỏ brandIndex (chỉ price, salesRank)", "0.2880", "-0.0390"],
            ],
        }],
        "nhan_xet": "brandIndex là đặc trưng quan trọng nhất (62.13%) vì mỗi hãng phần mềm thường chuyên về một mảng (ví dụ hãng game trẻ em, hãng diệt virus). Tuy nhiên, StringIndexer gán số nguyên 0..819 dễ gây thiên lệch cho biến có nhiều giá trị khác nhau (high cardinality) và vô nghĩa về mặt thứ tự với mô hình tuyến tính. Hướng thay thế tốt nhất là gộp các brand hiếm (< 5 mẫu) vào nhóm 'Other' rồi mã hóa bằng OneHotEncoder (đã chứng minh ở BT09 nâng LR lên 0.5989) hoặc Target Encoding có chuẩn hóa.",
        "images": [("bt14_1.png", "Hình 14.1: Kết quả featureImportances và thí nghiệm loại bỏ từng đặc trưng")],
    },
    {
        "id": "BT15",
        "title": "Bài tập 15. Thời gian chạy local so với cluster (Nâng cao)",
        "yeu_cau": "Chạy Random Forest (numTrees=50, seed=42, có train.cache()) 3 lần ở local[*] và 3 lần trên cụm spark://172.30.0.10:7077 (executor.memory=2g, executor.cores=2), so sánh và giải thích.",
        "cach_lam": "Viết chương trình BT15/bt15_benchmark.py, materialize train.cache() bằng train.count() trước khi đo 3 lần fit+evaluate liên tiếp trên local[*] và trên cụm 2 worker.",
        "ket_qua": "Cả hai chế độ cho cùng Accuracy = 0.3176. Thời gian trung bình 3 lần: local[*] = **5.07 giây** nhanh hơn cụm Standalone = **5.48 giây** (chậm hơn ~8%).",
        "tables": [{
            "headers": ["Chế độ chạy", "Lần 1 (s)", "Lần 2 (s)", "Lần 3 (s)", "Trung bình (s)", "Accuracy"],
            "rows": [
                ["local[*]", "6.13", "4.64", "4.44", "5.07 s", "0.3176"],
                ["Cluster (spark://172.30.0.10:7077, 2 workers)", "6.98", "4.82", "4.63", "5.48 s", "0.3176"],
            ],
        }],
        "nhan_xet": "Chạy trên cluster **không phải lúc nào cũng nhanh hơn local[*]**. Với tập dữ liệu nhỏ (4,007 dòng ≈ 172 KB), chi phí tuần tự hóa (serialization), gửi task qua mạng tới 2 worker và tổng hợp kết quả cây về Driver lớn hơn lợi ích chia nhỏ tính toán. Lần chạy 1 ở cả hai chế độ đều lâu hơn lần 2–3 do JVM warm-up và JIT compilation. Cụm cluster chỉ vượt trội rõ rệt khi dữ liệu lớn hàng trăm MB – hàng chục GB không vừa RAM 1 máy.",
        "images": [("bt15_1.png", "Hình 15.1: So sánh thời gian chạy 3 lần giữa local[*] và cụm 2 Worker")],
    },
    {
        "id": "BT16",
        "title": "Bài tập 16. Khảo sát số cây trong app.py (Về nhà)",
        "yeu_cau": "Chạy app.py ở chế độ local[*] với numTrees = 50 và 100, ghi nhận accuracy và thời gian chạy.",
        "cach_lam": "Chạy RandomForestClassifier trên chế độ local[*] (seed=42, maxBins=821) với numTrees = 50 và 100.",
        "ket_qua": "Tăng từ 50 lên 100 cây giúp Accuracy cải thiện nhẹ từ 0.3176 lên 0.3257 (+0.0081), nhưng thời gian chạy tăng gần gấp đôi (4.36s → 8.40s).",
        "tables": [{
            "headers": ["numTrees", "Test Accuracy", "Thời gian chạy (giây)"],
            "rows": [
                ["50", "0.3176", "4.36 s"],
                ["100", "0.3257", "8.40 s"],
            ],
        }],
        "nhan_xet": "Thời gian huấn luyện Random Forest tăng tuyến tính theo số cây (tỷ lệ ~1.93× khi tăng 2× số cây), trong khi độ cải thiện accuracy đã bão hòa do giới hạn về số lượng đặc trưng đầu vào.",
        "images": [("bt16_1.png", "Hình 16.1: Kết quả chạy app.py ở chế độ local với numTrees = 50 và 100")],
    },
    {
        "id": "BT17",
        "title": "Bài tập 17. Lưu và nạp lại mô hình (Về nhà)",
        "yeu_cau": "Lưu mô hình bằng model.write().overwrite().save('rf_model'), nạp lại bằng RandomForestClassificationModel.load('rf_model') trong chương trình thứ hai, dự đoán 10 dòng đầu tập test.",
        "cach_lam": "Viết 2 chương trình độc lập: BT17/bt17_save.py (huấn luyện & lưu ra /tmp/rf_model + lưu tập test Parquet) và BT17/bt17_load.py (nạp lại model, dự đoán 10 dòng đầu và kiểm tra accuracy).",
        "ket_qua": "Mô hình nạp lại chạy độc lập không cần huấn luyện lại, dự đoán đúng 7/10 dòng đầu tập test và đạt Accuracy toàn tập test = 0.3271 (khớp 100% mô hình gốc trước khi lưu).",
        "tables": [{
            "headers": ["Bước", "Chương trình", "Kết quả xác nhận"],
            "rows": [
                ["1. Lưu mô hình", "BT17/bt17_save.py", "Lưu thành công RandomForestClassificationModel tại /tmp/rf_model"],
                ["2. Nạp & dự đoán", "BT17/bt17_load.py", "Hiển thị 10 dòng (label, prediction); Accuracy = 0.3271 (khớp tuyệt đối)"],
            ],
        }],
        "nhan_xet": "Cơ chế tuần tự hóa mô hình của Spark ML (lưu cấu trúc cây và metadata dưới dạng Parquet) cho phép tách biệt hoàn toàn pha huấn luyện (offline training) và pha dự đoán (online/batch inference) trong sản xuất.",
        "images": [("bt17_1.png", "Hình 17.1: Kết quả chạy bt17_save.py và bt17_load.py dự đoán 10 dòng đầu tập test")],
    },
    {
        "id": "BT18",
        "title": "Bài tập 18. Biểu đồ so sánh các mô hình (Về nhà)",
        "yeu_cau": "Gộp kết quả 4 mô hình (DT, RF, LR, GBT) thành DataFrame, chuyển sang pandas bằng toPandas() và vẽ biểu đồ cột so sánh accuracy; ghi nhận và giải thích lỗi GBT trên nhãn nhiều lớp.",
        "cach_lam": "Ghi nhận kết quả 4 mô hình (+ mở rộng LR Z-score + OneHotEncoder), vẽ biểu đồ cột bằng matplotlib và lưu thành bt18_2.png.",
        "ket_qua": "Trên 24 lớp: LR (Z-score+OHE) = 0.5989, Random Forest = 0.3271, Decision Tree = 0.3149, Logistic Regression gốc = 0.2369; GBTClassifier ném ngoại lệ IllegalArgumentException (không hỗ trợ > 2 lớp).",
        "tables": [{
            "headers": ["Mô hình", "Test Accuracy (24 lớp)", "Trạng thái"],
            "rows": [
                ["Decision Tree", "0.3149", "Thành công"],
                ["Random Forest (numTrees=20)", "0.3271", "Thành công"],
                ["Logistic Regression (gốc)", "0.2369", "Thành công"],
                ["Logistic Regression (Z-score + OneHotEncoder)", "0.5989", "Thành công (Cao nhất)"],
                ["Gradient Boosted Trees (GBTClassifier)", "None (N/A)", "Lỗi: GBTClassifier trong Spark ML chỉ hỗ trợ phân loại nhị phân (2 lớp)"],
            ],
        }],
        "nhan_xet": "Giải thích lỗi GBT: Trong Apache Spark MLlib 3.5.3, GBTClassifier chỉ cài đặt hàm mất mát logistic cho bài toán nhị phân (nhãn 0/1). Khi gặp nhãn 24 lớp, Spark ném lỗi từ JVM khi gọi .fit(). Muốn dùng GBT cho nhiều lớp cần chuyển sang chiến lược OneVsRest hoặc bài toán nhị phân như BT12.",
        "images": [
            ("bt18_1.png", "Hình 18.1: Bảng kết quả 4 mô hình và thông báo lỗi GBT trên nhãn nhiều lớp"),
            ("bt18_2.png", "Hình 18.2: Biểu đồ cột so sánh Accuracy các mô hình phân loại Spark MLlib"),
        ],
    },
    {
        "id": "BT19",
        "title": "Bài tập 19. Câu hỏi lý thuyết (Về nhà)",
        "yeu_cau": "Trả lời ngắn gọn 3 câu hỏi: (a) vai trò StringIndexer, VectorAssembler, Pipeline; (b) vì sao accuracy không đủ khi mất cân bằng lớp; (c) khác nhau giữa local[*] và cluster.",
        "cach_lam": "Tổng hợp lý thuyết từ giáo trình & thực nghiệm trực tiếp qua BT01–BT18.",
        "ket_qua": (
            "(a) Vai trò 3 thành phần Spark ML: StringIndexer mã hóa cột chuỗi phân loại (brand, categories) thành chỉ số số nguyên theo tần suất giảm dần (phổ biến nhất là 0) kèm metadata phân loại. VectorAssembler gom nhiều cột đặc trưng rời rạc (số + chỉ số/vector one-hot) thành một cột vector duy nhất (features) mà mọi thuật toán MLlib yêu cầu. Pipeline đóng gói tuần tự toàn bộ Transformer và Estimator thành một luồng thống nhất, đảm bảo chỉ fit() trên tập train rồi áp dụng transform() đồng nhất cho tập test/sản xuất, ngăn chặn triệt để rò rỉ dữ liệu.\n"
            "(b) Vì sao Accuracy không đủ khi lớp mất cân bằng: Nếu lớp đa số chiếm 90% dữ liệu, một mô hình 'ngây thơ' luôn đoán lớp đa số vẫn đạt Accuracy = 90% dù hoàn toàn không nhận diện được lớp thiểu số (Recall lớp thiểu số = 0%). Trong thực nghiệm BT06, Accuracy đạt 0.3271 nhưng F1 chỉ 0.2588 phản ánh rõ sự kém hiệu quả ở các lớp nhỏ. Do đó cần kết hợp Precision, Recall, F1 và ma trận nhầm lẫn.\n"
            "(c) Khác nhau giữa local[*] và cluster: Ở chế độ local[*], Driver và Executor chạy chung trong 1 tiến trình JVM trên 1 máy (dùng hết CPU core nội bộ), không có chi phí mạng, phù hợp phát triển/dữ liệu nhỏ. Ở chế độ cluster (Standalone/YARN), Driver gửi tác vụ qua mạng tới nhiều Executor phân tán trên các Worker khác nhau; có thêm chi phí khởi tạo container, truyền dữ liệu (shuffle/broadcast) và đòi hỏi dữ liệu đầu vào phải truy cập được từ mọi Worker (HDFS/thư mục chia sẻ), nhưng có khả năng mở rộng ngang và xử lý dữ liệu vượt xa RAM 1 máy."
        ),
        "tables": [],
        "nhan_xet": "Cả 3 nguyên lý lý thuyết trên đều đã được kiểm chứng trực tiếp bằng số liệu thực nghiệm trong BT06 (Accuracy vs F1), BT11 (Pipeline chống data leakage) và BT15 (local[*] 5.07s vs cluster 5.48s).",
        "images": [],
    },
    {
        "id": "BT20",
        "title": "Bài tập 20. Chạy toàn bộ quy trình trên cụm Master–Worker (Về nhà)",
        "yeu_cau": "Chạy toàn bộ quy trình trên cụm 2 Worker, chụp giao diện Spark Master (:8080) lúc ứng dụng đang chạy, ghi rõ tên ứng dụng, số core, RAM/executor và thời gian chạy.",
        "cach_lam": "Gửi BT20/bt20_cluster_app.py lên spark://172.30.0.10:7077 với --executor-memory 2g --executor-cores 2, giữ SparkSession 15 giây cuối để chụp trực tiếp giao diện Master UI (:8080) ở cả trạng thái Running và Completed.",
        "ket_qua": "Ứng dụng AmazonMetadataCluster chạy thành công trên 2 Worker (spark-worker1 & spark-worker2), sử dụng 4 cores (2 cores/worker), 2.0 GiB RAM/executor, tổng thời gian huấn luyện 3 mô hình là 23.22 giây.",
        "tables": [{
            "headers": ["Thông số ứng dụng trên Spark Master UI (:8080)", "Giá trị thực tế"],
            "rows": [
                ["Tên ứng dụng (Application Name)", "AmazonMetadataCluster"],
                ["Master URL & số Worker ALIVE", "spark://172.30.0.10:7077 — 2 Workers ALIVE"],
                ["Tổng số Core sử dụng", "4 cores (2 cores × 2 workers)"],
                ["Bộ nhớ mỗi Executor", "2.0 GiB (2048 MiB)"],
                ["Kết quả Accuracy (DT / RF / LR)", "0.3149 / 0.3271 / 0.2369"],
                ["Tổng thời gian chạy", "23.22 giây"],
            ],
        }],
        "nhan_xet": "Giao diện Spark Master (:8080) hiển thị rõ 2 Worker đang phân bổ đều tài nguyên cho ứng dụng AmazonMetadataCluster khi chạy (Hình 20.2) và chuyển sang Completed Applications sau khi hoàn tất (Hình 20.3).",
        "images": [
            ("bt20_1.png", "Hình 20.1: Kết quả terminal chạy toàn bộ quy trình trên cụm 2 Worker"),
            ("bt20_2.png", "Hình 20.2: Giao diện Spark Master (:8080) tại thời điểm AmazonMetadataCluster đang chạy (RUNNING)"),
            ("bt20_3.png", "Hình 20.3: Giao diện Spark Master (:8080) sau khi ứng dụng hoàn thành (COMPLETED)"),
        ],
    },
    {
        "id": "BT21",
        "title": "Bài tập 21. Xử lý mất cân bằng lớp (Nâng cao – Về nhà)",
        "yeu_cau": "Tính trọng số w = N / (K × N_c), truyền weightCol='w' cho LogisticRegression, so sánh f1 và weightedRecall trước/sau và nhận xét tác động lên các lớp ít mẫu.",
        "cach_lam": "Tính cột trọng số w cho từng lớp trên tập train rồi huấn luyện LogisticRegression(maxIter=50) không có và có weightCol='w'.",
        "ket_qua": "Khi bật weightCol='w' trên 24 lớp có nhiều lớp cực hiếm (chỉ vài mẫu), F1 giảm từ 0.1306 xuống 0.0413 và WeightedRecall giảm từ 0.2382 xuống 0.0431.",
        "tables": [{
            "headers": ["Phương pháp (Logistic Regression, features gốc)", "Accuracy", "F1 (weighted)", "WeightedPrecision", "WeightedRecall"],
            "rows": [
                ["Không dùng trọng số", "0.2382", "0.1306", "0.1116", "0.2382"],
                ["Có dùng weightCol='w' (nghịch đảo tần suất)", "0.0431", "0.0413", "0.0472", "0.0431"],
            ],
        }],
        "nhan_xet": "Kết quả thực nghiệm cho thấy một bài học quan trọng: công thức trọng số nghịch đảo tuyến tính w = N / (K × N_c) gán trọng số cực lớn (hàng trăm lần) cho các lớp chỉ có 1–5 mẫu nhiễu, khiến biên quyết định tuyến tính bị kéo lệch hoàn toàn về các lớp hiếm và phá vỡ độ chính xác trên các lớp chính. Khi có nhiều lớp cực hiếm, nên dùng trọng số làm mượt (sqrt hoặc log) hoặc gộp lớp hiếm trước khi đánh trọng số.",
        "images": [("bt21_1.png", "Hình 21.1: So sánh Logistic Regression trước và sau khi dùng weightCol='w'")],
    },
    {
        "id": "BT22",
        "title": "Bài tập 22. Điền giá trị khuyết bằng Imputer (Nâng cao – Về nhà)",
        "yeu_cau": "Ép kiểu price và salesRank sang double, dùng Imputer(strategy='median') điền giá trị khuyết (loại dòng thiếu nhãn), so sánh số dòng giữ lại và accuracy với na.drop(), nêu giả định cơ chế thiếu dữ liệu.",
        "cach_lam": "Đọc amazon_metadata_with_nulls.csv, giữ các dòng có đủ categories & brand (23,037 dòng), đặt Imputer(strategy='median') vào Pipeline (fit chỉ trên tập train!) rồi huấn luyện RandomForest(numTrees=20, seed=42).",
        "ket_qua": "Imputer giữ lại được **23,037 dòng** (tăng thêm **+19,030 dòng**, gấp 5.75 lần so với 4,007 dòng của na.drop()), nhưng Test Accuracy giảm từ 0.3271 xuống 0.2565.",
        "tables": [{
            "headers": ["Phương pháp xử lý khuyết", "Số dòng giữ lại", "Test Accuracy (RF numTrees=20)"],
            "rows": [
                ["na.drop() (loại dòng thiếu)", "4,007", "0.3271"],
                ["Imputer(strategy='median')", "23,037 (+19,030 dòng)", "0.2565"],
            ],
        }],
        "nhan_xet": "Ưu điểm của Imputer là tận dụng được tối đa 23,037 mẫu (giữ lại thông tin brand của 19,030 sản phẩm thiếu giá/rank). Nhược điểm: vì tỷ lệ thiếu price lên tới >80%, phần lớn dữ liệu bị điền cùng một hằng số trung vị làm giảm mạnh phương sai và độ phân biệt của cột price. Về lý thuyết, điền khuyết bằng trung vị đòi hỏi giả định dữ liệu thiếu hoàn toàn ngẫu nhiên (MCAR) hoặc thiếu ngẫu nhiên có điều kiện (MAR); nếu thiếu có hệ thống (MNAR — ví dụ phần mềm cũ ngừng bán mới thiếu giá), điền trung vị sẽ làm méo phân bố.",
        "images": [("bt22_1.png", "Hình 22.1: So sánh na.drop() và Imputer(strategy='median')")],
    },
    {
        "id": "BT23",
        "title": "Bài tập 23. Bài toán hồi quy dự đoán giá (Nâng cao – Về nhà)",
        "yeu_cau": "Dự đoán price từ salesRank và brandIndex bằng LinearRegression và RandomForestRegressor, đánh giá RMSE, MAE, R² và đối chiếu với mô hình cơ sở (luôn dự đoán trung bình tập train).",
        "cach_lam": "Lọc price trong khoảng (0, 1000] để tránh ngoại lai cực đoan, chia train/test (seed=42), tính mean(price) trên train = $40.80 làm mô hình cơ sở, sau đó huấn luyện LinearRegression và RandomForestRegressor.",
        "ket_qua": "Mô hình cơ sở đạt RMSE = 78.14, MAE = 36.59, R² = -0.0010; LinearRegression gần như tương đương (RMSE = 78.15, R² = -0.0013); RandomForestRegressor trên brandIndex dạng số bị overfitting nặng (RMSE = 142.35, R² = -2.3219).",
        "tables": [{
            "headers": ["Mô hình dự đoán price ($)", "RMSE", "MAE", "R²"],
            "rows": [
                ["Cơ sở (dự đoán trung bình train = $40.80)", "78.14", "36.59", "-0.0010"],
                ["LinearRegression", "78.15", "36.56", "-0.0013"],
                ["RandomForestRegressor (numTrees=20)", "142.35", "82.80", "-2.3219"],
            ],
        }],
        "nhan_xet": "Kết quả R² <= 0 ở cả 3 mô hình chứng tỏ chỉ riêng salesRank và brandIndex không đủ tín hiệu để dự đoán giá phần mềm (vì cùng một hãng có thể bán cả tiện ích $10 lẫn gói doanh nghiệp $500). Cần bổ sung đặc trưng văn bản (tiêu đề, mô tả sản phẩm, phiên bản Pro/Enterprise) và danh mục sản phẩm mới có thể hồi quy giá hiệu quả.",
        "images": [("bt23_1.png", "Hình 23.1: Bảng so sánh RMSE, MAE, R² giữa mô hình cơ sở, LinearRegression và RandomForestRegressor")],
    },
    {
        "id": "BT24",
        "title": "Bài tập 24. Thiết kế thí nghiệm lặp lại 5 seed (Nâng cao – Về nhà)",
        "yeu_cau": "Chạy 5 lần với 5 seed khác nhau cho DT, RF, LR; báo cáo mean ± std của accuracy, đánh giá độ tin cậy của kết luận và nêu hạn chế khi chỉ có 5 lần chạy.",
        "cach_lam": "Chạy 5 seed [42, 7, 2024, 123, 999] cho cả 3 mô hình (fit mới Pipeline trên từng tập train), tính trung bình và độ lệch chuẩn mẫu.",
        "ket_qua": "Random Forest đạt 0.3458 ± 0.0169, cao hơn Decision Tree (0.3148 ± 0.0184) và vượt trội hẳn Logistic Regression gốc (0.2415 ± 0.0066).",
        "tables": [{
            "headers": ["Mô hình", "Seed 42", "Seed 7", "Seed 2024", "Seed 123", "Seed 999", "Mean ± Std"],
            "rows": [
                ["Decision Tree", "0.3149", "0.2844", "0.3268", "0.3161", "0.3317", "0.3148 ± 0.0184"],
                ["Random Forest", "0.3271", "0.3355", "0.3684", "0.3578", "0.3403", "0.3458 ± 0.0169"],
                ["Logistic Regression", "0.2369", "0.2372", "0.2362", "0.2503", "0.2469", "0.2415 ± 0.0066"],
            ],
        }],
        "nhan_xet": "Khoảng dao động của RF (0.3458 ± 0.0169) tách biệt hoàn toàn với LR gốc (0.2415 ± 0.0066), và cao hơn DT trên cả 5/5 seed (hiệu trung bình +0.0310 > 1.7×std), nên có thể kết luận khá tự tin rằng RF tốt hơn DT và LR gốc. Tuy nhiên, hạn chế khi chỉ chạy 5 seed là số mẫu thống kê nhỏ (df=4), khoảng tin cậy rộng và chưa phải kiểm định giả thuyết chặt chẽ (như 10-fold CV hoặc paired t-test).",
        "images": [("bt24_1.png", "Hình 24.1: Kết quả thí nghiệm lặp lại 5 seed cho DT, RF và LR")],
    },
    {
        "id": "BT25",
        "title": "Bài tập 25. Báo cáo tổng hợp và phân tích hạn chế (Nâng cao – Về nhà)",
        "yeu_cau": "Tổng hợp toàn bộ quy trình (dữ liệu, tiền xử lý, mô hình, kết quả), phân tích tối thiểu 5 hạn chế bắt buộc và đề xuất ít nhất 2 hướng cải tiến.",
        "cach_lam": "Tổng hợp toàn diện số liệu đo được từ BT01–BT24 kèm biểu đồ tổng hợp Mean ± Std (Hình 25.1).",
        "ket_qua": (
            "1. Tổng quan dữ liệu & tiền xử lý: Bộ dữ liệu thật Amazon Metadata (Software, 26,790 bản ghi gốc) sau khi lọc còn 4,007 mẫu sạch (loại 84.38% do thiếu price/rank), gồm 24 danh mục và 908 thương hiệu. Mọi bước tiền xử lý (StringIndexer, OneHotEncoder, StandardScaler, VectorAssembler) đều được đóng gói trong Spark ML Pipeline và chỉ fit trên tập train (80%) để chống rò rỉ dữ liệu.\n"
            "2. Tổng hợp kết quả chính: Trên bài toán 24 lớp, Logistic Regression kết hợp Z-score + OneHotEncoder đạt Accuracy cao nhất (**0.5989**), theo sau là Random Forest tinh chỉnh bằng CrossValidator (maxDepth=10, numTrees=50: **0.4697**), Random Forest mặc định (**0.3458 ± 0.0169** qua 5 seed), Decision Tree (**0.3148 ± 0.0184**) và LR chưa mã hóa one-hot (**0.2415 ± 0.0066**). Trên bài toán nhị phân dự đoán phân khúc giá (BT12), GBTClassifier dẫn đầu với **Accuracy = 0.7820, AUC = 0.8017**. Về hiệu năng hệ thống (BT15), trên dữ liệu nhỏ (4,007 dòng), local[*] (5.07s) nhanh hơn cụm 2 Worker (5.48s) do chi phí điều phối mạng.\n"
            "3. Phân tích 5 hạn chế cốt lõi:\n"
            "   (1) Số đặc trưng quá ít: Chỉ dùng 3 trường (price, salesRank, brand) bỏ qua toàn bộ thông tin ngữ nghĩa giàu có trong title, description, feature và also_buy.\n"
            "   (2) Nhãn nhiều lớp, mất cân bằng và còn nhiễu: 24 lớp với Top 5 chiếm 64.2%, thậm chí có lỗi mã hóa HTML ('Education &amp; Reference' tách rời 'Education & Reference'), khiến F1 (~0.25) thấp hơn nhiều so với Accuracy.\n"
            "   (3) Cách mã hóa thương hiệu (brandIndex): 908 brand (12.52% brand ở tập test chưa gặp ở train); dùng StringIndexer dạng số nguyên gây méo nặng cho mô hình tuyến tính (0.2382 vs 0.5989 khi dùng OneHotEncoder).\n"
            "   (4) Nguy cơ rò rỉ thông tin (Data Leakage): Như BT11 đã đo, fit tiền xử lý trên toàn bộ tập dữ liệu trước khi chia làm tăng giả tạo accuracy (+0.0027); ngoài ra việc mất 84.38% dòng khi na.drop() có thể gây thiên lệch chọn mẫu.\n"
            "   (5) Giới hạn khái quát hóa: Kết quả đo được trên danh mục Software (~4,007 dòng sạch) không thể tự động suy rộng sang các danh mục khác như Electronics hay Books (vốn có hàng trăm nghìn mẫu, phân bố giá và thương hiệu hoàn toàn khác).\n"
            "4. Hướng cải tiến đề xuất:\n"
            "   - Cải tiến 1 (Kỹ thuật đặc trưng văn bản & làm sạch nhãn): Giải mã HTML (html.unescape) để chuẩn hóa nhãn; trích xuất TF-IDF / Word2Vec từ tiêu đề (title) và mô tả sản phẩm bằng Spark ML Tokenizer + HashingTF + IDF.\n"
            "   - Cải tiến 2 (Xử lý brand hiếm & biến đổi log): Gộp các brand xuất hiện < 5 lần vào nhóm 'Other' rồi áp dụng OneHotEncoder; biến đổi log1p(price) và log1p(salesRank) để giảm độ lệch phải trước khi chuẩn hóa Z-score.\n"
            "   - Cải tiến 3 (Đánh giá & tối ưu hóa): Áp dụng Stratified K-Fold CV (thay cho randomSplit đơn lẻ) và mở rộng thử nghiệm trên nhiều danh mục lớn (Electronics, Video Games) trên cụm HDFS + Spark để đánh giá đúng khả năng mở rộng ngang."
        ),
        "tables": [],
        "nhan_xet": "Thực hành Buổi 05 giúp nắm vững toàn bộ quy trình xây dựng ứng dụng học máy phân tán chuẩn mực trên Apache Spark MLlib — từ xử lý dữ liệu thô, chống rò rỉ dữ liệu bằng Pipeline, đánh giá đa độ đo đến triển khai và phân tích hiệu năng trên cụm Master–Worker.",
        "images": [("bt25_1.png", "Hình 25.1: Biểu đồ tổng hợp Accuracy trung bình ± độ lệch chuẩn qua 5 seed (DT, RF, LR)")],
    },
]

CODE_MAP = {
    "BT01": ["prepare_amazon.py", "run_mllib_all.py"],
    "BT15": ["bt15_benchmark.py"],
    "BT17": ["bt17_save.py", "bt17_load.py"],
    "BT20": ["bt20_cluster_app.py"],
}


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def distribute():
    for ex in EXERCISES:
        bt_dir = os.path.join(ROOT, ex["id"])
        os.makedirs(bt_dir, exist_ok=True)
        num = ex["id"][2:]
        log_src = os.path.join(LOG_DIR, f"bt{num}.log")
        if os.path.exists(log_src):
            shutil.copyfile(log_src, os.path.join(bt_dir, "output.log"))
        for img_name, _ in ex["images"]:
            src = os.path.join(SHOT_DIR, img_name)
            if not os.path.exists(src):
                raise FileNotFoundError(f"Missing screenshot: {src}")
            shutil.copyfile(src, os.path.join(bt_dir, img_name))
        for code_fn in CODE_MAP.get(ex["id"], []):
            csrc = os.path.join(SCRIPTS_DIR, code_fn)
            if os.path.exists(csrc):
                shutil.copyfile(csrc, os.path.join(bt_dir, code_fn))


def build_docx():
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.8)
        sec.bottom_margin = Inches(0.8)
        sec.left_margin = Inches(0.85)
        sec.right_margin = Inches(0.85)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(11.5)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.15

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("TRƯỜNG ĐẠI HỌC CÔNG THƯƠNG TP. HỒ CHÍ MINH\nKHOA CÔNG NGHỆ THÔNG TIN – BỘ MÔN KHOA HỌC DỮ LIỆU")
    r.bold = True
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(14)
    r2 = p2.add_run("BÁO CÁO THỰC HÀNH BUỔI 05\nPHÂN TÍCH VÀ PHÂN LOẠI SẢN PHẨM AMAZON METADATA VỚI APACHE SPARK MLLIB\n(TRỌN BỘ PHẦN I TRÊN LỚP BT01–BT15 & PHẦN II VỀ NHÀ BT16–BT25)")
    r2.bold = True
    r2.font.size = Pt(14.5)
    r2.font.color.rgb = RGBColor(0x0F, 0x4C, 0x81)

    info_tbl = doc.add_table(rows=5, cols=2)
    info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    info_tbl.style = "Table Grid"
    for idx, (k, v) in enumerate([
        ("Học phần", "Thực hành Nhập môn Big Data (Mã HP: 0101101972 / 01201058)"),
        ("Sinh viên thực hiện", "Tăng Gia Huy — MSSV: 2001230313"),
        ("Phạm vi báo cáo", "Trọn bộ 25 bài tập: Phần I (BT01–BT15) & Phần II (BT16–BT25)"),
        ("Môi trường cụm thực tế", "Cụm 3 node Ubuntu 22.04: spark-master (172.30.0.10), spark-worker1 (172.30.0.11), spark-worker2 (172.30.0.12)"),
        ("Phần mềm & Dữ liệu", "OpenJDK 11, Apache Spark 3.5.3, PySpark 3.5.3 MLlib; Amazon Metadata (Software — 26,790 bản ghi UCSD)"),
    ]):
        c0, c1 = info_tbl.rows[idx].cells
        c0.width = Inches(2.0)
        c1.width = Inches(4.7)
        set_cell_shading(c0, "E8F0FE")
        r0 = c0.paragraphs[0].add_run(k)
        r0.bold = True
        c1.paragraphs[0].add_run(v)

    doc.add_paragraph()

    for i, ex in enumerate(EXERCISES):
        if i == 0:
            sh = doc.add_heading("PHẦN I. BÀI TẬP THỰC HÀNH TRÊN LỚP (BT01 – BT15)", level=1)
            sh.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        elif i == 15:
            doc.add_page_break()
            sh = doc.add_heading("PHẦN II. BÀI TẬP VỀ NHÀ (BT16 – BT25)", level=1)
            sh.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

        h = doc.add_heading(ex["title"], level=2)
        h.runs[0].font.color.rgb = RGBColor(0x0F, 0x4C, 0x81)

        for label, body in [
            ("1. Yêu cầu: ", ex["yeu_cau"]),
            ("2. Cách làm: ", ex["cach_lam"]),
            ("3. Kết quả: ", ex["ket_qua"]),
        ]:
            para = doc.add_paragraph()
            rl = para.add_run(label)
            rl.bold = True
            para.add_run(body.replace("**", ""))

        for tbl_data in ex["tables"]:
            t = doc.add_table(rows=1 + len(tbl_data["rows"]), cols=len(tbl_data["headers"]))
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            t.style = "Table Grid"
            for ci, htext in enumerate(tbl_data["headers"]):
                cell = t.rows[0].cells[ci]
                set_cell_shading(cell, "1B365D")
                rp = cell.paragraphs[0].add_run(htext)
                rp.bold = True
                rp.font.size = Pt(10.5)
                rp.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            for ri, row in enumerate(tbl_data["rows"], start=1):
                for ci, val in enumerate(row):
                    cell = t.rows[ri].cells[ci]
                    if ri % 2 == 0:
                        set_cell_shading(cell, "F5F7FA")
                    rp = cell.paragraphs[0].add_run(val.replace("**", ""))
                    rp.font.size = Pt(10.5)
            doc.add_paragraph()

        for img_name, caption in ex["images"]:
            img_path = os.path.join(ROOT, ex["id"], img_name)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.add_run().add_picture(img_path, width=Inches(5.9))
            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rc = p_cap.add_run(caption)
            rc.italic = True
            rc.font.size = Pt(10)
            rc.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

        p_nx = doc.add_paragraph()
        r_nx = p_nx.add_run("4. Nhận xét ngắn: ")
        r_nx.bold = True
        p_nx.add_run(ex["nhan_xet"].replace("**", ""))

    out_docx = os.path.join(ROOT, "baocao.docx")
    doc.save(out_docx)
    dcheck = Document(out_docx)
    print(f"Saved {out_docx} ({os.path.getsize(out_docx):,} bytes) | Embedded images: {len(dcheck.inline_shapes)}")


if __name__ == "__main__":
    distribute()
    build_docx()
