"""
tests/test_app.py
-----------------
Kiểm thử ứng dụng Flask (trang phân tích duy nhất):
  - Trang chủ (/) & thẻ responsive viewport
  - Các đường dẫn không tồn tại trả về 404
  - API /analyze với văn bản hợp lệ, rỗng, quá ngắn, quá dài, mô hình chưa sẵn sàng (503)
"""

import os
import sys
import pytest

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from app import create_app
import app.routes as routes_module


@pytest.fixture
def client():
    app = create_app({"TESTING": True})
    with app.test_client() as test_client:
        yield test_client


def test_index_renders_and_responsive_meta(client):
    resp = client.get("/")
    assert resp.status_code == 200
    html = resp.get_data(as_text=True)
    assert 'name="viewport"' in html
    assert "newsInput" in html
    assert "analyzeBtn" in html
    assert "sampleFakeBtn" in html
    assert "sampleRealBtn" in html


def test_removed_and_unknown_pages_return_404(client):
    for path in ["/stats", "/about", "/history", "/khong-ton-tai"]:
        resp = client.get(path)
        assert resp.status_code == 404


def test_analyze_valid_text(client):
    resp = client.post("/analyze", json={
        "text": "Chính phủ Việt Nam vừa thông qua kế hoạch phát triển hạ tầng giao thông quốc gia."
    })
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["error"] is None
    assert data["label"] in (0, 1)
    assert data["label_text"] in ("Tin thật", "Tin giả")
    assert "probability_real" in data
    assert "probability_fake" in data
    assert "top_keywords" in data


def test_analyze_empty_text(client):
    resp = client.post("/analyze", json={"text": "   "})
    assert resp.status_code == 400
    assert "error" in resp.get_json()


def test_analyze_short_text(client):
    resp = client.post("/analyze", json={"text": "Alo"})
    assert resp.status_code == 400
    assert "error" in resp.get_json()


def test_analyze_too_long_text(client):
    long_text = "a" * 10005
    resp = client.post("/analyze", json={"text": long_text})
    assert resp.status_code == 400
    assert "error" in resp.get_json()


def test_analyze_when_model_not_loaded(client, monkeypatch):
    monkeypatch.setattr(routes_module, "is_model_loaded", lambda: False)
    resp = client.post("/analyze", json={
        "text": "Nội dung bài viết hợp lệ để kiểm tra phản hồi khi mô hình chưa sẵn sàng."
    })
    assert resp.status_code == 503
    assert "error" in resp.get_json()
