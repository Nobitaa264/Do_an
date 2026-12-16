"""
main.py - Điểm khởi chạy ứng dụng Flask
Vietnamese Fake News Detection System

Chạy: python main.py
"""

import sys
import os

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

# Đảm bảo thư mục gốc dự án nằm trong Python path
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)


def main():
    """Khởi chạy Flask server."""
    # Import tại đây để tránh lỗi circular import và chỉ load khi cần
    from app import create_app

    app = create_app()
    debug_mode = os.environ.get("FLASK_DEBUG", "0") == "1"
    print("=" * 55)
    print("  Vietnamese Fake News Detection System")
    print("  Truy cập: http://127.0.0.1:5000")
    print("  Nhấn Ctrl+C để dừng")
    print("=" * 55)
    app.run(debug=debug_mode, host="127.0.0.1", port=5000)


if __name__ == "__main__":
    main()
