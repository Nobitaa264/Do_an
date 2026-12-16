"""
src/predict.py
--------------
Module dự đoán văn bản mới từ mô hình đã huấn luyện.
Dùng bởi ứng dụng Flask (app/routes.py).

Cung cấp:
  - predict_text(text): Dự đoán nhãn + xác suất + từ khóa TF-IDF nổi bật
  - load_model(): Nạp mô hình từ disk (gọi 1 lần khi khởi động Flask)
"""

import os
import sys
import logging

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import numpy as np
import joblib

from src.preprocess import preprocess_text, MIN_TEXT_LENGTH, MAX_TEXT_LENGTH

logger = logging.getLogger(__name__)

MODELS_DIR = os.path.join(BASE_DIR, "models")

# Toàn cục - nạp 1 lần
_tfidf = None
_model = None


def load_model():
    """Nạp TF-IDF và MNB model từ disk vào bộ nhớ toàn cục."""
    global _tfidf, _model
    tfidf_path = os.path.join(MODELS_DIR, "tfidf_vectorizer.joblib")
    model_path = os.path.join(MODELS_DIR, "nb_model.joblib")
    for p in [tfidf_path, model_path]:
        if not os.path.exists(p):
            raise FileNotFoundError(
                f"Khong tim thay mo hinh tai: {p}. "
                "Vui long chay 'python src/train.py' truoc."
            )
    _tfidf = joblib.load(tfidf_path)
    _model = joblib.load(model_path)
    logger.info("Da nap mo hinh thanh cong. Vocab: %d", len(_tfidf.vocabulary_))
    return _tfidf, _model


def is_model_loaded() -> bool:
    """Kiểm tra mô hình đã được nạp chưa."""
    return _tfidf is not None and _model is not None


def get_top_tfidf_keywords(text_clean: str, top_n: int = 10) -> list[dict]:
    """
    Trả về top N từ có trọng số TF-IDF cao nhất trong văn bản.

    Args:
        text_clean: Văn bản đã tiền xử lý.
        top_n: Số từ khóa muốn lấy.

    Returns:
        Danh sách dict {"word": str, "score": float}
    """
    if _tfidf is None:
        return []

    vec = _tfidf.transform([text_clean])
    feature_names = _tfidf.get_feature_names_out()

    # Lấy các feature có giá trị != 0
    cx = vec.tocoo()
    pairs = [(feature_names[j], float(v)) for j, v in zip(cx.col, cx.data)]
    pairs.sort(key=lambda x: x[1], reverse=True)

    return [{"word": w, "score": round(s, 4)} for w, s in pairs[:top_n]]


def predict_text(raw_text: str) -> dict:
    """
    Dự đoán văn bản tin tức mới.

    Args:
        raw_text: Văn bản gốc từ người dùng (chưa tiền xử lý).

    Returns:
        dict với các trường:
          - label (int): 0 = Tin thật, 1 = Tin giả
          - label_text (str): "Tin thật" hoặc "Tin giả"
          - probability_real (float): Xác suất là Tin thật [0,1]
          - probability_fake (float): Xác suất là Tin giả [0,1]
          - confidence_level (str): "Cao" / "Trung bình" / "Thấp"
          - confidence_note (str): Diễn giải cho người dùng
          - top_keywords (list): Top từ khóa TF-IDF nổi bật
          - text_length (int): Độ dài văn bản gốc
          - error (str | None): Lỗi nếu có
    """
    if not is_model_loaded():
        try:
            load_model()
        except FileNotFoundError as e:
            return {"error": str(e)}

    # --- Kiểm tra đầu vào ---
    if not raw_text or not isinstance(raw_text, str):
        return {"error": "Vui lòng nhập nội dung bài viết."}

    raw_text = raw_text.strip()
    if len(raw_text) < MIN_TEXT_LENGTH:
        return {
            "error": f"Nội dung quá ngắn (tối thiểu {MIN_TEXT_LENGTH} ký tự). "
                     "Vui lòng nhập thêm nội dung."
        }

    if len(raw_text) > MAX_TEXT_LENGTH:
        raw_text = raw_text[:MAX_TEXT_LENGTH]

    # --- Tiền xử lý (cùng pipeline với train) ---
    text_clean = preprocess_text(raw_text, tokenize=True)

    if not text_clean or len(text_clean.strip()) < MIN_TEXT_LENGTH:
        return {"error": "Văn bản không còn nội dung hợp lệ sau tiền xử lý. Vui lòng nhập nội dung khác."}

    # --- Vectorize & Predict ---
    X_vec  = _tfidf.transform([text_clean])
    label  = int(_model.predict(X_vec)[0])
    proba  = _model.predict_proba(X_vec)[0]

    prob_real = float(proba[0])
    prob_fake = float(proba[1])
    max_prob  = max(prob_real, prob_fake)

    # --- Mức độ tin cậy (theo xác suất lớp được chọn) ---
    if max_prob >= 0.80:
        confidence_level = "Cao"
        confidence_note = (
            "Mô hình phân loại với độ tin cậy thống kê cao. "
            "Tuy nhiên, xác suất này chỉ phản ánh mức độ khớp với đặc trưng từ vựng huấn luyện, "
            "không khẳng định tính xác thực tuyệt đối của bài viết."
        )
    elif max_prob >= 0.60:
        confidence_level = "Trung bình"
        confidence_note = (
            "Mô hình có mức độ tin cậy trung bình đối với dự đoán này. "
            "Bạn nên đối chiếu thêm với các nguồn tin báo chí chính thống."
        )
    else:
        confidence_level = "Thấp"
        confidence_note = (
            "Mô hình có độ tin cậy thấp (xác suất hai lớp gần mức 50/50) do bài viết chứa ít đặc trưng rõ ràng. "
            "Vui lòng kiểm chứng thông tin từ nhiều nguồn chính thống khác nhau."
        )

    # --- Top từ khóa TF-IDF ---
    top_keywords = get_top_tfidf_keywords(text_clean, top_n=10)

    return {
        "label":            label,
        "label_text":       "Tin thật" if label == 0 else "Tin giả",
        "probability_real": round(prob_real, 4),
        "probability_fake": round(prob_fake, 4),
        "confidence_level": confidence_level,
        "confidence_note":  confidence_note,
        "top_keywords":     top_keywords,
        "text_length":      len(raw_text),
        "text_clean_len":   len(text_clean),
        "error":            None,
    }


if __name__ == "__main__":
    # Kiểm tra nhanh
    test_cases = [
        "Chính phủ Việt Nam vừa thông báo kế hoạch phát triển kinh tế 2025, "
        "tập trung vào chuyển đổi số và năng lượng tái tạo.",
        "SHOCKING! Uống nước chanh vào buổi sáng có thể chữa khỏi ung thư trong 7 ngày!",
        "",   # rỗng
        "Hi",  # quá ngắn
    ]
    print("=== Kiem tra predict_text ===")
    for t in test_cases:
        result = predict_text(t)
        print(f"\nInput: {t[:60]!r}...")
        if result.get("error"):
            print(f"  → Loi: {result['error']}")
        else:
            print(f"  → Nhan: {result['label_text']} | "
                  f"Real: {result['probability_real']:.3f} | "
                  f"Fake: {result['probability_fake']:.3f} | "
                  f"Confidence: {result['confidence_level']}")
            print(f"  → Top keywords: {[k['word'] for k in result['top_keywords'][:5]]}")
