# Vietnamese Fake News Detection System

Hệ thống phát hiện tin tức giả tiếng Việt sử dụng thuật toán **TF-IDF** kết hợp **Multinomial Naive Bayes**, xây dựng trên nền tảng **Python** và **Flask**.

---

## 1. Mục tiêu đề tài

- Tự động phân loại bài viết tiếng Việt thành **Tin thật (0)** hoặc **Tin giả (1)**.
- Tiền xử lý văn bản tiếng Việt chuẩn mực: chuẩn hóa Unicode NFC, làm sạch HTML/URL/email, tách từ tiếng Việt bằng **Underthesea**, giữ nguyên dấu và các từ phủ định (*không, chưa, chẳng...*).
- Trích xuất đặc trưng bằng **TF-IDF Vectorizer** và huấn luyện phân loại bằng **Multinomial Naive Bayes**.
- Đánh giá mô hình chặt chẽ (khử trùng lặp và kiểm tra rò rỉ dữ liệu giữa các tập trước khi chia 70/15/15).
- Cung cấp giao diện web trực quan, tinh gọn cho phép nhập hoặc chọn mẫu thử bài viết, xem xác suất dự đoán hai lớp, diễn giải mức độ tin cậy và từ khóa TF-IDF nổi bật.

---

## 2. Cấu trúc thư mục

```text
FakeNewsDetection/
├── data_raw/                    # Dữ liệu gốc ViFN V2 (train_data.csv, val_data.csv)
├── data/
│   ├── processed/               # Dữ liệu sạch đã chia train/val/test (70/15/15)
│   └── reports/                 # 9 biểu đồ EDA, đánh giá và bảng kết quả thực nghiệm
├── models/                      # Mô hình đã huấn luyện (.joblib) & metrics.json
├── scripts/
│   ├── prepare_data.py          # Hợp nhất, tiền xử lý, khử trùng lặp và chia tập
│   └── generate_report_docx.py  # Tạo file báo cáo Word (.docx) chuẩn mẫu Khoa
├── src/
│   ├── eda.py                   # Khám phá dữ liệu & xuất biểu đồ EDA
│   ├── preprocess.py            # Module tiền xử lý 7 bước dùng chung cho train & predict
│   ├── train.py                 # Grid Search 90 cấu hình TF-IDF + MultinomialNB trên Val
│   ├── evaluate.py              # Đánh giá cuối cùng trên Test & xuất biểu đồ
│   └── predict.py               # Module suy luận & trích xuất từ khóa TF-IDF
├── app/
│   ├── __init__.py              # Flask Application Factory
│   ├── routes.py                # Route trang phân tích (/) & API (/analyze)
│   ├── templates/               # Giao diện HTML5 + Bootstrap 5 (base, index, error)
│   └── static/                  # CSS & JavaScript phía trình duyệt
├── tests/
│   ├── test_pipeline.py         # Kiểm thử pipeline ML & xử lý ngoại lệ (10 tests)
│   └── test_app.py              # Kiểm thử Flask routes & API (7 tests)
├── docs/
│   └── BAO_CAO_DO_AN.docx       # Báo cáo đồ án định dạng Word chuẩn mẫu môn học
├── mau_kiem_tra.txt             # Bộ 10 mẫu tin thật/tin giả độc lập để kiểm tra nhanh
├── main.py                      # Điểm khởi chạy ứng dụng Flask
├── requirements.txt
└── .gitignore
```

---

## 3. Cài đặt môi trường (Windows PowerShell)

```powershell
# 1. Di chuyển vào thư mục dự án
cd D:\NAM3\Do_an_chuyen_nganh\FakeNewsDetection

# 2. Tạo môi trường ảo (nếu chưa có)
python -m venv venv

# 3. Kích hoạt môi trường ảo
.\venv\Scripts\Activate.ps1

# 4. Cài đặt thư viện
pip install -r requirements.txt
```

---

## 4. Hướng dẫn chạy toàn bộ quy trình

### Bước 1: Khám phá dữ liệu (EDA)
```powershell
.\venv\Scripts\python.exe src/eda.py
```
Kết quả biểu đồ được lưu tại `data/reports/`.

### Bước 2: Tiền xử lý & chia tập dữ liệu (70/15/15)
```powershell
.\venv\Scripts\python.exe scripts/prepare_data.py
```
Tạo ra `data/processed/train.csv`, `val.csv`, `test.csv` và `metadata.json`.

### Bước 3: Huấn luyện & tối ưu tham số trên Validation
```powershell
.\venv\Scripts\python.exe src/train.py
```
Thử nghiệm 90 cấu hình, lưu mô hình tốt nhất vào `models/` và bảng kết quả vào `data/reports/experiment_results.csv`.

### Bước 4: Đánh giá cuối cùng trên tập Test
```powershell
.\venv\Scripts\python.exe src/evaluate.py
```
Xuất các chỉ số ra terminal, lưu `models/metrics.json` và các biểu đồ vào `data/reports/`.

### Bước 5: Chạy ứng dụng web Flask
```powershell
.\venv\Scripts\python.exe main.py
```
Mở trình duyệt và truy cập: **http://127.0.0.1:5000**

---

## 5. Kết quả thực nghiệm thực tế

- **Dữ liệu gốc:** 2.502 mẫu (`train_data.csv`: 2.001, `val_data.csv`: 501). Sau khi khử trùng lặp (608 mẫu trùng) và loại bỏ 2 mẫu rỗng: còn **1.892 mẫu** duy nhất (1.249 Tin thật, 643 Tin giả).
- **Phân chia 70/15/15 (stratify):** Train = 1.324 | Validation = 284 | Test = 284 (0 mẫu rò rỉ giữa các tập).
- **Cấu hình tối ưu (theo F1-macro trên Validation = 0.8881):**
  - `max_features = 5000`, `ngram_range = (1, 1)`, `min_df = 3`, `sublinear_tf = True`, `alpha = 0.1` (kích thước từ điển: 2.618 từ).
- **Kết quả trên tập Test (284 mẫu):**
  - **Accuracy:** `86.97%` (`0.8697`)
  - **Precision (macro):** `0.8850`
  - **Recall (macro):** `0.8226`
  - **F1-macro:** `0.8431`
  - **Tin thật (0):** Precision `0.8545`, Recall `0.9681`, F1 `0.9077` (188 mẫu)
  - **Tin giả (1):** Precision `0.9155`, Recall `0.6771`, F1 `0.7784` (96 mẫu)

---

## 6. Chạy kiểm thử tự động

```powershell
.\venv\Scripts\pytest.exe -v tests/
```
