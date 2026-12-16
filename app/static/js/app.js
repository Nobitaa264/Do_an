/**
 * app.js - Xử lý giao diện phân tích tin tức phía client
 */

function updateCharCount() {
  const input = document.getElementById('newsInput');
  const counter = document.getElementById('charCount');
  if (!input || !counter) return;
  const len = input.value.length;
  counter.textContent = `${len.toLocaleString('vi-VN')} / 10,000 ký tự`;
}

document.addEventListener('DOMContentLoaded', () => {
  const newsInput = document.getElementById('newsInput');
  const analyzeBtn = document.getElementById('analyzeBtn');
  const clearBtn = document.getElementById('clearBtn');
  const loadingSection = document.getElementById('loadingSection');
  const resultSection = document.getElementById('resultSection');
  const errorSection = document.getElementById('errorSection');
  const errorText = document.getElementById('errorText');

  if (!newsInput || !analyzeBtn) return;

  newsInput.addEventListener('input', updateCharCount);
  updateCharCount();

  if (clearBtn) {
    clearBtn.addEventListener('click', () => {
      newsInput.value = '';
      updateCharCount();
      resultSection?.classList.add('d-none');
      errorSection?.classList.add('d-none');
      newsInput.focus();
    });
  }

  analyzeBtn.addEventListener('click', async () => {
    const text = newsInput.value.trim();

    resultSection?.classList.add('d-none');
    errorSection?.classList.add('d-none');

    if (!text) {
      if (errorText) errorText.textContent = 'Vui lòng nhập nội dung bài viết để phân tích.';
      errorSection?.classList.remove('d-none');
      return;
    }

    loadingSection?.classList.remove('d-none');
    analyzeBtn.disabled = true;

    try {
      const response = await fetch('/analyze', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text })
      });

      const data = await response.json();

      if (!response.ok || data.error) {
        if (errorText) errorText.textContent = data.error || 'Đã xảy ra lỗi khi phân tích.';
        errorSection?.classList.remove('d-none');
        return;
      }

      renderResult(data);
    } catch (err) {
      if (errorText) errorText.textContent = 'Không thể kết nối đến máy chủ. Vui lòng thử lại.';
      errorSection?.classList.remove('d-none');
    } finally {
      loadingSection?.classList.add('d-none');
      analyzeBtn.disabled = false;
    }
  });
});

function renderResult(data) {
  const resultSection = document.getElementById('resultSection');
  const verdictCard = document.getElementById('verdictCard');
  const verdictIcon = document.getElementById('verdictIcon');
  const verdictLabel = document.getElementById('verdictLabel');
  const verdictConfidence = document.getElementById('verdictConfidence');

  const probRealBar = document.getElementById('probRealBar');
  const probFakeBar = document.getElementById('probFakeBar');
  const probRealText = document.getElementById('probRealText');
  const probFakeText = document.getElementById('probFakeText');

  const confidenceNoteText = document.getElementById('confidenceNoteText');
  const keywordsList = document.getElementById('keywordsList');

  const isReal = data.label === 0;
  verdictCard.classList.remove('verdict-real', 'verdict-fake');
  verdictCard.classList.add(isReal ? 'verdict-real' : 'verdict-fake');

  verdictIcon.innerHTML = isReal
    ? '<i class="bi bi-check-circle-fill text-success"></i>'
    : '<i class="bi bi-exclamation-octagon-fill text-danger"></i>';

  verdictLabel.textContent = isReal ? 'TIN THẬT (Real News)' : 'TIN GIẢ (Fake News)';
  const confDisplay = data.confidence_level === 'Trung binh' ? 'Trung bình' :
                      data.confidence_level === 'Thap' ? 'Thấp' : data.confidence_level;
  verdictConfidence.textContent = `Mức độ tin cậy mô hình: ${confDisplay}`;

  const realPct = (data.probability_real * 100).toFixed(1);
  const fakePct = (data.probability_fake * 100).toFixed(1);

  probRealBar.style.width = `${realPct}%`;
  probFakeBar.style.width = `${fakePct}%`;
  probRealText.textContent = `${realPct}%`;
  probFakeText.textContent = `${fakePct}%`;

  confidenceNoteText.textContent = data.confidence_note || '';

  // Render top keywords safely (prevent XSS using textContent)
  keywordsList.innerHTML = '';
  const keywords = data.top_keywords || [];
  if (keywords.length === 0) {
    const emptyMsg = document.createElement('span');
    emptyMsg.className = 'text-muted small';
    emptyMsg.textContent = 'Không trích xuất được từ khóa nổi bật từ từ điển huấn luyện.';
    keywordsList.appendChild(emptyMsg);
  } else {
    keywords.forEach((kw) => {
      const badge = document.createElement('span');
      badge.className = 'keyword-badge';

      const wordSpan = document.createElement('span');
      wordSpan.textContent = kw.word.replaceAll('_', ' ');

      const scoreSpan = document.createElement('span');
      scoreSpan.className = 'keyword-score';
      scoreSpan.textContent = kw.score.toFixed(3);

      badge.appendChild(wordSpan);
      badge.appendChild(scoreSpan);
      keywordsList.appendChild(badge);
    });
  }

  resultSection.classList.remove('d-none');
  resultSection.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}
