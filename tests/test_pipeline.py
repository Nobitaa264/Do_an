"""
tests/test_pipeline.py
----------------------
Kiểm thử toàn diện cho pipeline ML:
  1. Đọc dữ liệu & xử lý lỗi thiếu file dữ liệu
  2. Tiền xử lý văn bản (HTML, URL, Unicode, từ phủ định, tiếng Việt có dấu)
  3. Kiểm tra nhãn hợp lệ & bắt lỗi thiếu cột / nhãn sai kiểu
  4. Huấn luyện mô hình TF-IDF + MultinomialNB
  5. Lưu, tải mô hình & bắt lỗi thiếu file mô hình
  6. Dự đoán văn bản mới, văn bản rỗng, văn bản quá ngắn
"""

import os
import sys
import tempfile

import pandas as pd
import joblib
import pytest
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.naive_bayes import MultinomialNB

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import src.eda as eda_module
import src.predict as predict_module
from src.eda import load_raw_data
from src.preprocess import preprocess_text, preprocess_dataframe
from src.predict import predict_text, load_model


# 1. Kiểm tra đọc dữ liệu & xử lý lỗi file không tồn tại
def test_load_raw_data():
    train_df, val_df = load_raw_data()
    assert len(train_df) == 2001
    assert len(val_df) == 501
    assert set(["content", "label"]).issubset(train_df.columns)
    assert set(["content", "label"]).issubset(val_df.columns)


def test_load_raw_data_missing_file(tmp_path, monkeypatch):
    monkeypatch.setattr(eda_module, "DATA_RAW_DIR", str(tmp_path))
    with pytest.raises(FileNotFoundError):
        load_raw_data()


# 2. Kiểm tra tiền xử lý văn bản & giữ dấu / phủ định / thứ tự HTML entity
def test_preprocess_text_preserves_accents_and_negation():
    raw = "<p>Tin &amp; tức: https://example.com Không, chưa, chẳng có bằng chứng nào! Tỷ lệ &lt; 5% và &gt; 2%.</p>"
    cleaned = preprocess_text(raw, tokenize=True)
    assert "http" not in cleaned
    assert "<p>" not in cleaned
    assert "&amp;" not in cleaned
    assert "&lt;" not in cleaned
    # Giữ từ phủ định, dấu tiếng Việt và nội dung nằm giữa &lt; ... &gt;
    assert "không" in cleaned
    assert "chưa" in cleaned
    assert "chẳng" in cleaned
    assert "5%" in cleaned or "5 %" in cleaned
    assert "bằng_chứng" in cleaned or "bằng chứng" in cleaned


def test_preprocess_empty_and_non_string():
    assert preprocess_text("") == ""
    assert preprocess_text("   ") == ""
    assert preprocess_text(None) == ""


# 3. Kiểm tra nhãn hợp lệ và xử lý ngoại lệ trong preprocess_dataframe
def test_preprocess_dataframe_filters_invalid_labels_and_duplicates():
    df = pd.DataFrame({
        "content": [
            "Đây là tin tức hợp lệ về kinh tế Việt Nam năm 2025.",
            "Đây là tin tức hợp lệ về kinh tế Việt Nam năm 2025.",  # trùng lặp
            "Tin giả lan truyền trên mạng xã hội cần kiểm chứng.",
            "Nội dung nhãn sai không hợp lệ cần loại bỏ.",
            "   ",  # rỗng
        ],
        "label": [0, 0, 1, 99, 0],
    })
    cleaned = preprocess_dataframe(df, tokenize=False, verbose=False)
    assert len(cleaned) == 2
    assert set(cleaned["label"].unique()).issubset({0, 1})


def test_preprocess_dataframe_invalid_schema_and_label_type():
    with pytest.raises(ValueError):
        preprocess_dataframe(pd.DataFrame({"wrong_col": ["abc"]}), verbose=False)

    with pytest.raises(ValueError):
        preprocess_dataframe(
            pd.DataFrame({"content": ["Nội dung bài viết hợp lệ dài hơn mười ký tự"], "label": ["khong_phai_so"]}),
            tokenize=False,
            verbose=False,
        )


# 4 & 5. Kiểm tra huấn luyện, lưu, tải mô hình & lỗi thiếu mô hình
def test_train_save_and_load_model():
    texts = [
        "chính_phủ việt_nam ban_hành chính_sách mới về giáo_dục",
        "bộ y_tế công_bố kế_hoạch tiêm_chủng mở_rộng toàn_quốc",
        "ngân_hàng nhà_nước điều_chỉnh lãi_suất ổn_định kinh_tế",
        "uống nước chanh chữa khỏi ung_thư trong bảy ngày chia_sẻ ngay",
        "tin sốc phát_hiện người ngoài hành_tinh hạ_cánh tại hà_nội",
        "bí_mật động_trời bị giấu kín suốt nhiều năm qua",
    ]
    labels = [0, 0, 0, 1, 1, 1]

    vec = TfidfVectorizer(ngram_range=(1, 2), sublinear_tf=True)
    X_vec = vec.fit_transform(texts)
    clf = MultinomialNB(alpha=0.5)
    clf.fit(X_vec, labels)

    with tempfile.TemporaryDirectory() as tmpdir:
        vec_path = os.path.join(tmpdir, "vec.joblib")
        clf_path = os.path.join(tmpdir, "clf.joblib")
        joblib.dump(vec, vec_path)
        joblib.dump(clf, clf_path)

        vec_loaded = joblib.load(vec_path)
        clf_loaded = joblib.load(clf_path)

        pred = clf_loaded.predict(vec_loaded.transform(["chính_phủ ban_hành chính_sách mới"]))
        assert pred[0] in (0, 1)


def test_load_model_missing_directory(tmp_path, monkeypatch):
    monkeypatch.setattr(predict_module, "MODELS_DIR", str(tmp_path))
    with pytest.raises(FileNotFoundError):
        load_model()


# 6, 7, 8, 9. Kiểm tra dự đoán văn bản mới, rỗng, quá ngắn, tiếng Việt có dấu
def test_predict_text_valid_vietnamese():
    load_model()
    res = predict_text("Bộ Giáo dục và Đào tạo công bố lịch thi tốt nghiệp THPT quốc gia năm nay.")
    assert res["error"] is None
    assert res["label"] in (0, 1)
    assert res["label_text"] in ("Tin thật", "Tin giả")
    assert res["confidence_level"] in ("Cao", "Trung bình", "Thấp")
    assert abs((res["probability_real"] + res["probability_fake"]) - 1.0) < 1e-3
    assert isinstance(res["top_keywords"], list)


def test_predict_text_empty_and_short():
    load_model()
    res_empty = predict_text("")
    assert res_empty["error"] is not None

    res_short = predict_text("Ngắn")
    assert res_short["error"] is not None
