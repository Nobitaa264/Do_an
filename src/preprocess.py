"""
src/preprocess.py
-----------------
Module tiền xử lý văn bản tiếng Việt cho bài toán phát hiện tin tức giả.
Dùng chung cho cả luồng huấn luyện và luồng dự đoán của ứng dụng web.

Quy trình:
  1. Chuẩn hóa Unicode NFC
  2. Chuyển sang chữ thường
  3. Loại bỏ thẻ HTML
  4. Giải mã HTML entity
  5. Loại bỏ URL và email
  6. Chuẩn hóa khoảng trắng
  7. Tách từ tiếng Việt bằng Underthesea

Lưu ý quan trọng:
  - KHÔNG xóa dấu tiếng Việt
  - KHÔNG xóa từ phủ định (không, chưa, chẳng, ...)
  - KHÔNG áp dụng stopwords tùy tiện
  - Dùng cùng hàm cho train và predict để tránh train-serving skew
"""

import os
import re
import html
import unicodedata
import logging

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

import pandas as pd

try:
    from underthesea import word_tokenize as _word_tokenize
except Exception:  # pragma: no cover
    _word_tokenize = None

logger = logging.getLogger(__name__)

# Giới hạn độ dài văn bản đầu vào (ký tự) - bảo vệ server
MAX_TEXT_LENGTH = 50_000
MIN_TEXT_LENGTH = 10  # Văn bản quá ngắn không đủ thông tin


def normalize_unicode(text: str) -> str:
    """Chuẩn hóa Unicode NFC để đảm bảo nhất quán ký tự tiếng Việt."""
    return unicodedata.normalize("NFC", text)


def decode_html_entities(text: str) -> str:
    """Giải mã HTML entity: &amp; -> &, &lt; -> <, &#39; -> ', ..."""
    return html.unescape(text)


def remove_html_tags(text: str) -> str:
    """Loại bỏ thẻ HTML còn sót lại trong văn bản."""
    # Xử lý thẻ script/style cùng nội dung bên trong
    text = re.sub(r"<(script|style)[^>]*>.*?</(script|style)>", " ", text,
                  flags=re.DOTALL | re.IGNORECASE)
    # Loại bỏ thẻ HTML còn lại
    text = re.sub(r"<[^>]+>", " ", text)
    return text


def remove_urls_and_emails(text: str) -> str:
    """Loại bỏ URL và địa chỉ email."""
    # URL (http, https, ftp, www)
    text = re.sub(
        r"(https?://|ftp://|www\.)\S+", " ", text, flags=re.IGNORECASE
    )
    # Email
    text = re.sub(r"\S+@\S+\.\S+", " ", text)
    return text


def normalize_whitespace(text: str) -> str:
    """Chuẩn hóa khoảng trắng: xóa tab, newline thừa, khoảng trắng liên tiếp."""
    text = re.sub(r"[\t\r\n]+", " ", text)
    text = re.sub(r" {2,}", " ", text)
    return text.strip()


def tokenize_vietnamese(text: str) -> str:
    """
    Tách từ tiếng Việt bằng Underthesea.
    Trả về chuỗi với các token cách nhau bằng dấu cách đơn.
    Từ ghép tiếng Việt được nối bằng dấu gạch dưới (mặc định của underthesea).
    """
    if _word_tokenize is None:
        return text
    try:
        return _word_tokenize(text, format="text")
    except Exception as e:
        logger.warning("Underthesea word_tokenize loi: %s. Giu nguyen van ban.", e)
        return text


def preprocess_text(text: str, tokenize: bool = True) -> str:
    """
    Hàm tiền xử lý văn bản hoàn chỉnh.
    Dùng chung cho cả train và predict.

    Args:
        text: Văn bản đầu vào (tiếng Việt).
        tokenize: Có áp dụng tách từ Underthesea không (mặc định True).

    Returns:
        Văn bản đã được làm sạch và tách từ.
        Trả về chuỗi rỗng nếu văn bản không hợp lệ sau tiền xử lý.
    """
    if not isinstance(text, str):
        return ""

    # Giới hạn độ dài đầu vào (bảo vệ server)
    if len(text) > MAX_TEXT_LENGTH:
        text = text[:MAX_TEXT_LENGTH]

    # Bước 1: Chuẩn hóa Unicode NFC
    text = normalize_unicode(text)

    # Bước 2: Chuyển sang chữ thường
    text = text.lower()

    # Bước 3: Loại bỏ thẻ HTML trước khi giải mã entity (tránh xóa nhầm &lt;...&gt;)
    text = remove_html_tags(text)

    # Bước 4: Giải mã HTML entity
    text = decode_html_entities(text)

    # Bước 5: Loại bỏ URL và email
    text = remove_urls_and_emails(text)

    # Bước 6: Chuẩn hóa khoảng trắng
    text = normalize_whitespace(text)

    # Bước 7: Tách từ tiếng Việt
    if tokenize and len(text) >= MIN_TEXT_LENGTH:
        text = tokenize_vietnamese(text)

    return text


def preprocess_dataframe(df: pd.DataFrame,
                          content_col: str = "content",
                          label_col: str = "label",
                          tokenize: bool = True,
                          verbose: bool = True) -> pd.DataFrame:
    """
    Tiền xử lý toàn bộ DataFrame.

    Args:
        df: DataFrame gốc có cột content và label.
        content_col: Tên cột nội dung văn bản.
        label_col: Tên cột nhãn.
        tokenize: Có áp dụng tách từ không.
        verbose: In log thống kê.

    Returns:
        DataFrame đã làm sạch, bỏ trùng lặp và nhãn hợp lệ.
    """
    if verbose:
        print(f"\n{'='*55}")
        print("  TIEN XU LY DU LIEU")
        print(f"{'='*55}")
        print(f"So mau ban dau: {len(df):,}")

    df = df.copy()

    # --- Kiểm tra cột ---
    if content_col not in df.columns or label_col not in df.columns:
        raise ValueError(
            f"DataFrame phai co cot '{content_col}' va '{label_col}'. "
            f"Cac cot hien tai: {list(df.columns)}"
        )

    # --- Bước 1: Loại bỏ hàng có nội dung null ---
    n_before = len(df)
    df = df.dropna(subset=[content_col, label_col])
    if verbose and len(df) < n_before:
        print(f"  → Xoa {n_before - len(df):,} hang co gia tri null")

    # --- Bước 2: Kiểm tra nhãn hợp lệ (chỉ 0 và 1) ---
    n_before = len(df)
    valid_labels = {0, 1}
    # Thử chuyển nhãn sang int nếu chưa phải
    try:
        df[label_col] = df[label_col].astype(int)
    except (ValueError, TypeError):
        raise ValueError(
            f"Cot nhan '{label_col}' chua gia tri khong the chuyen sang int."
        )
    df = df[df[label_col].isin(valid_labels)]
    if verbose and len(df) < n_before:
        print(f"  → Xoa {n_before - len(df):,} hang co nhan khong hop le")

    # --- Bước 3: Tiền xử lý nội dung văn bản ---
    if verbose:
        print(f"  → Bat dau tien xu ly van ban ({len(df):,} mau)...")

    df["content_clean"] = df[content_col].apply(
        lambda x: preprocess_text(x, tokenize=tokenize)
    )

    # --- Bước 4: Loại bỏ văn bản rỗng sau tiền xử lý ---
    n_before = len(df)
    df = df[df["content_clean"].str.strip().str.len() >= MIN_TEXT_LENGTH]
    if verbose and len(df) < n_before:
        print(f"  → Xoa {n_before - len(df):,} hang rong sau tien xu ly")

    # --- Bước 5: Loại bỏ trùng lặp theo nội dung đã làm sạch ---
    n_before = len(df)
    df = df.drop_duplicates(subset=["content_clean"])
    if verbose:
        print(f"  → Xoa trung lap: {n_before - len(df):,} mau")

    # --- Reset index ---
    df = df.reset_index(drop=True)

    if verbose:
        print(f"\n  So mau sau tien xu ly: {len(df):,}")
        label_counts = df[label_col].value_counts().sort_index()
        print(f"  Nhan 0 (Tin that): {label_counts.get(0, 0):,}")
        print(f"  Nhan 1 (Tin gia):  {label_counts.get(1, 0):,}")
        print(f"{'='*55}\n")

    return df[[content_col, "content_clean", label_col]]


if __name__ == "__main__":
    # Kiểm tra nhanh module
    test_texts = [
        "Chính phủ Việt Nam thông báo kế hoạch phát triển kinh tế mới.",
        "<p>Tin <b>giả</b>: &amp; không có cơ sở!</p>",
        "https://example.com/fake-news Đây là tin tức chưa được kiểm chứng.",
        "   ",  # Văn bản rỗng
        "Không, chưa, chẳng có bằng chứng nào.",  # Giữ từ phủ định
    ]
    print("=== Kiem tra preprocess_text ===")
    for t in test_texts:
        result = preprocess_text(t)
        print(f"  Input : {t[:60]!r}")
        print(f"  Output: {result[:80]!r}")
        print()
