"""
app/routes.py
-------------
Định nghĩa route Flask cho ứng dụng phát hiện tin tức giả (trang phân tích duy nhất).

Routes:
  GET  /        → Trang phân tích tin tức
  POST /analyze → API phân tích JSON
"""

import logging
from flask import Blueprint, render_template, request, jsonify

from src.predict import predict_text, is_model_loaded

bp = Blueprint("main", __name__)
logger = logging.getLogger(__name__)

MAX_INPUT_CHARS = 10_000  # Giới hạn văn bản người dùng nhập vào


@bp.route("/")
def index():
    model_ready = is_model_loaded()
    return render_template("index.html", model_ready=model_ready)


@bp.route("/analyze", methods=["POST"])
def analyze():
    """Nhận văn bản từ form/JSON, trả về kết quả phân tích dạng JSON."""
    if request.is_json:
        data = request.get_json(silent=True) or {}
        text = data.get("text", "")
    else:
        text = request.form.get("text", "")

    if not text or not isinstance(text, str):
        return jsonify({"error": "Vui lòng nhập nội dung bài viết."}), 400

    text = text.strip()
    if len(text) > MAX_INPUT_CHARS:
        return jsonify({
            "error": f"Nội dung quá dài (tối đa {MAX_INPUT_CHARS:,} ký tự)."
        }), 400

    if not is_model_loaded():
        return jsonify({
            "error": "Mô hình chưa sẵn sàng. Vui lòng chạy 'python src/train.py' trước."
        }), 503

    try:
        result = predict_text(text)
    except Exception:
        logger.exception("Loi du doan:")
        return jsonify({"error": "Lỗi hệ thống khi phân tích. Vui lòng thử lại."}), 500

    if result.get("error"):
        return jsonify({"error": result["error"]}), 400

    return jsonify(result), 200


@bp.app_errorhandler(404)
def not_found(e):
    return render_template("error.html", code=404,
                           message="Trang không tồn tại."), 404


@bp.app_errorhandler(500)
def server_error(e):
    return render_template("error.html", code=500,
                           message="Lỗi máy chủ nội bộ."), 500


@bp.app_errorhandler(413)
def too_large(e):
    return render_template("error.html", code=413,
                           message="Dữ liệu gửi lên quá lớn."), 413
