"""
app/__init__.py
---------------
Flask Application Factory (chỉ giữ lại trang phân tích tin tức).
"""

import os
import logging
from flask import Flask

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s"
)


def create_app(test_config: dict | None = None) -> Flask:
    """Tạo và cấu hình Flask app."""
    app = Flask(__name__,
                template_folder="templates",
                static_folder="static")

    # Cấu hình bảo mật cơ bản
    app.config["SECRET_KEY"] = os.environ.get(
        "SECRET_KEY", "vifnd-secret-key-do-not-expose-2024"
    )
    app.config["MAX_CONTENT_LENGTH"] = 1 * 1024 * 1024  # Giới hạn 1MB
    app.config["JSON_AS_ASCII"] = False  # Hỗ trợ tiếng Việt trong JSON

    if test_config:
        app.config.update(test_config)

    # --- Nạp mô hình ML (1 lần khi khởi động) ---
    from src.predict import load_model
    model_path = os.path.join(BASE_DIR, "models", "nb_model.joblib")
    if os.path.exists(model_path):
        try:
            load_model()
            app.logger.info("✓ Mo hinh ML da duoc nap thanh cong.")
        except Exception as e:
            app.logger.warning("⚠ Khong the nap mo hinh: %s", e)
    else:
        app.logger.warning(
            "⚠ Chua tim thay mo hinh. Chay 'python src/train.py' truoc."
        )

    # --- Đăng ký Blueprint routes ---
    from app.routes import bp
    app.register_blueprint(bp)

    return app
