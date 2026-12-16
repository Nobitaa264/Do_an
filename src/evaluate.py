"""
src/evaluate.py
---------------
Đánh giá cuối cùng mô hình tốt nhất trên tập TEST.
Tập Test chỉ được dùng DUY NHẤT 1 lần ở bước này.

Xuất:
  - Báo cáo phân loại chi tiết
  - Confusion Matrix
  - Biểu đồ so sánh Precision/Recall/F1 theo lớp
  - Biểu đồ phân bố xác suất dự đoán
  - Lưu metrics.json (tổng hợp kết quả đánh giá và siêu tham số)

Chạy: python src/evaluate.py
"""

import os
import sys
import json
import warnings
warnings.filterwarnings("ignore")

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import pandas as pd
import numpy as np
import joblib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import seaborn as sns

from sklearn.metrics import (
    accuracy_score, precision_score, recall_score,
    f1_score, confusion_matrix
)

PROCESSED_DIR = os.path.join(BASE_DIR, "data", "processed")
MODELS_DIR    = os.path.join(BASE_DIR, "models")
REPORTS_DIR   = os.path.join(BASE_DIR, "data", "reports")

LABEL_NAMES = {0: "Tin that", 1: "Tin gia"}


def load_model():
    """Nạp TF-IDF vectorizer và mô hình MNB đã lưu."""
    tfidf_path = os.path.join(MODELS_DIR, "tfidf_vectorizer.joblib")
    model_path = os.path.join(MODELS_DIR, "nb_model.joblib")
    for p in [tfidf_path, model_path]:
        if not os.path.exists(p):
            raise FileNotFoundError(
                f"Khong tim thay {p}. Chay 'python src/train.py' truoc."
            )
    tfidf = joblib.load(tfidf_path)
    model = joblib.load(model_path)
    return tfidf, model


def plot_confusion_matrix(cm: np.ndarray, labels: list):
    """Vẽ Confusion Matrix dạng heatmap."""
    fig, ax = plt.subplots(figsize=(7, 6))
    sns.heatmap(
        cm, annot=True, fmt="d", cmap="Blues",
        xticklabels=labels, yticklabels=labels,
        linewidths=0.5, ax=ax,
        annot_kws={"size": 14, "weight": "bold"}
    )
    ax.set_xlabel("Nhan du doan", fontsize=12)
    ax.set_ylabel("Nhan thuc te", fontsize=12)
    ax.set_title("Confusion Matrix (Test Set)", fontsize=14, fontweight="bold")

    # Thêm % vào ô
    total = cm.sum()
    for i in range(cm.shape[0]):
        for j in range(cm.shape[1]):
            pct = cm[i, j] / total * 100
            ax.text(j + 0.5, i + 0.72, f"({pct:.1f}%)",
                    ha="center", va="center", fontsize=9, color="gray")

    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "07_confusion_matrix.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 07_confusion_matrix.png")


def plot_metrics_by_class(report_dict: dict, label_names: list):
    """Biểu đồ so sánh Precision, Recall, F1 theo từng lớp."""
    metrics = ["precision", "recall", "f1-score"]
    metric_labels = ["Precision", "Recall", "F1-score"]
    colors = ["#3498db", "#e67e22", "#e74c3c"]

    x = np.arange(len(label_names))
    width = 0.25

    fig, ax = plt.subplots(figsize=(9, 5))
    for i, (m, ml, c) in enumerate(zip(metrics, metric_labels, colors)):
        vals = [report_dict.get(str(lbl), report_dict.get(lbl, {})).get(m, 0)
                for lbl in [0, 1]]
        bars = ax.bar(x + i * width, vals, width, label=ml, color=c, alpha=0.85)
        for bar, val in zip(bars, vals):
            ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.005,
                    f"{val:.3f}", ha="center", va="bottom", fontsize=9)

    ax.set_xticks(x + width)
    ax.set_xticklabels(label_names, fontsize=11)
    ax.set_ylim(0, 1.15)
    ax.set_ylabel("Diem so")
    ax.set_title("So sanh Precision / Recall / F1 theo lop (Test Set)",
                 fontweight="bold", fontsize=12)
    ax.legend()
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "08_metrics_by_class.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 08_metrics_by_class.png")


def plot_probability_distribution(y_test, y_proba, label_names: list):
    """Biểu đồ phân bố xác suất dự đoán lớp 'Tin giả' theo nhãn thực tế."""
    fig, axes = plt.subplots(1, 2, figsize=(13, 5))
    fig.suptitle("Phan bo xac suat du doan (xac suat la Tin gia)",
                 fontsize=13, fontweight="bold")
    colors = {0: "#2ecc71", 1: "#e74c3c"}

    for ax, (lbl, name) in zip(axes, label_names.items()):
        mask = np.array(y_test) == lbl
        probs = y_proba[mask, 1]  # xác suất lớp "Tin giả"
        ax.hist(probs, bins=30, color=colors[lbl], alpha=0.75, edgecolor="white")
        ax.axvline(0.5, color="black", linestyle="--", lw=1.5, label="Nguong 0.5")
        ax.set_title(f"Mau thuc te: {name} (n={mask.sum():,})", fontsize=11)
        ax.set_xlabel("Xac suat du doan la Tin gia")
        ax.set_ylabel("So luong mau")
        ax.legend()
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "09_probability_distribution.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 09_probability_distribution.png")


def main():
    os.makedirs(REPORTS_DIR, exist_ok=True)

    print("\n" + "="*60)
    print("  DANH GIA MO HINH TREN TAP TEST")
    print("="*60)

    # --- 1. Tải mô hình ---
    print("\n[1] Dang nap mo hinh...")
    tfidf, model = load_model()
    print(f"    TF-IDF: vocab_size={len(tfidf.vocabulary_):,}")
    print(f"    Model: MultinomialNB(alpha={model.alpha})")

    # --- 2. Đọc tập Test ---
    print("\n[2] Dang doc tap Test...")
    test_df = pd.read_csv(os.path.join(PROCESSED_DIR, "test.csv"))
    X_test  = test_df["content_clean"].fillna("")
    y_test  = test_df["label"].values
    print(f"    So mau Test: {len(X_test):,}")
    print(f"    - Tin that (0): {(y_test==0).sum():,}")
    print(f"    - Tin gia  (1): {(y_test==1).sum():,}")

    # --- 3. Dự đoán ---
    print("\n[3] Dang du doan...")
    X_test_vec = tfidf.transform(X_test)
    y_pred     = model.predict(X_test_vec)
    y_proba    = model.predict_proba(X_test_vec)

    # --- 4. Tính chỉ số ---
    acc  = accuracy_score(y_test, y_pred)
    prec = precision_score(y_test, y_pred, average="macro", zero_division=0)
    rec  = recall_score(y_test, y_pred, average="macro", zero_division=0)
    f1   = f1_score(y_test, y_pred, average="macro", zero_division=0)
    f1_w = f1_score(y_test, y_pred, average="weighted", zero_division=0)
    cm   = confusion_matrix(y_test, y_pred)

    report_dict = {}
    for lbl in [0, 1]:
        mask = y_test == lbl
        if mask.sum() > 0:
            report_dict[lbl] = {
                "precision": float(precision_score(y_test==lbl, y_pred==lbl, zero_division=0)),
                "recall":    float(recall_score(y_test==lbl, y_pred==lbl, zero_division=0)),
                "f1-score":  float(f1_score(y_test==lbl, y_pred==lbl, zero_division=0)),
                "support":   int(mask.sum()),
            }

    print(f"\n[4] Ket qua danh gia tren TAP TEST:")
    print(f"  {'='*40}")
    print(f"  Accuracy  : {acc:.4f}  ({acc*100:.2f}%)")
    print(f"  Precision : {prec:.4f} (macro)")
    print(f"  Recall    : {rec:.4f} (macro)")
    print(f"  F1-macro  : {f1:.4f}")
    print(f"  F1-weighted: {f1_w:.4f}")
    print(f"\n  Chi tiet theo lop:")
    for lbl, name in LABEL_NAMES.items():
        m = report_dict.get(lbl, {})
        print(f"    [{lbl}] {name}:")
        print(f"         Precision: {m.get('precision', 0):.4f}")
        print(f"         Recall:    {m.get('recall', 0):.4f}")
        print(f"         F1-score:  {m.get('f1-score', 0):.4f}")
        print(f"         Support:   {m.get('support', 0):,}")
    print(f"\n  Confusion Matrix:")
    print(f"    {cm}")
    label_list = [LABEL_NAMES[l] for l in sorted(LABEL_NAMES.keys())]
    print(f"    (Hang: thuc te, Cot: du doan | {' | '.join(label_list)})")

    # --- 5. Vẽ biểu đồ ---
    print(f"\n[5] Dang ve bieu do danh gia...")
    plot_confusion_matrix(cm, label_list)
    plot_metrics_by_class(report_dict, label_list)
    plot_probability_distribution(y_test, y_proba, LABEL_NAMES)

    # --- 6. Lưu metrics.json (dùng cho web) ---
    # Đọc metadata dataset
    meta_path = os.path.join(PROCESSED_DIR, "metadata.json")
    dataset_meta = {}
    if os.path.exists(meta_path):
        with open(meta_path, encoding="utf-8") as f:
            dataset_meta = json.load(f)

    metrics_full = {
        "test_metrics": {
            "accuracy":    round(float(acc), 4),
            "precision":   round(float(prec), 4),
            "recall":      round(float(rec), 4),
            "f1_macro":    round(float(f1), 4),
            "f1_weighted": round(float(f1_w), 4),
        },
        "per_class": {
            str(lbl): {
                "name":      LABEL_NAMES[lbl],
                "precision": round(report_dict[lbl]["precision"], 4),
                "recall":    round(report_dict[lbl]["recall"], 4),
                "f1_score":  round(report_dict[lbl]["f1-score"], 4),
                "support":   report_dict[lbl]["support"],
            }
            for lbl in [0, 1] if lbl in report_dict
        },
        "confusion_matrix": cm.tolist(),
        "label_names": LABEL_NAMES,
        "dataset": {
            "total_raw":    dataset_meta.get("total_raw", 2502),
            "total_clean":  dataset_meta.get("total_clean", 0),
            "train_size":   dataset_meta.get("train_size", 0),
            "val_size":     dataset_meta.get("val_size", 0),
            "test_size":    dataset_meta.get("test_size", 0),
            "train_real":   dataset_meta.get("train_real", 0),
            "train_fake":   dataset_meta.get("train_fake", 0),
        },
        "model_info": {
            "vectorizer":   "TfidfVectorizer",
            "classifier":   "MultinomialNB",
            "vocab_size":   len(tfidf.vocabulary_),
            "alpha":        float(model.alpha),
        }
    }

    # Đọc best_params từ metrics_basic nếu có
    basic_path = os.path.join(MODELS_DIR, "metrics_basic.json")
    if os.path.exists(basic_path):
        with open(basic_path, encoding="utf-8") as f:
            basic = json.load(f)
        metrics_full["best_params"] = basic.get("best_params", {})
        metrics_full["val_metrics"] = basic.get("val_metrics", {})

    metrics_path = os.path.join(MODELS_DIR, "metrics.json")
    with open(metrics_path, "w", encoding="utf-8") as f:
        json.dump(metrics_full, f, ensure_ascii=False, indent=2)
    print(f"\n[6] Luu metrics day du: models/metrics.json")
    print(f"\n✓ Danh gia mo hinh hoan tat!\n")
    print("  Tiep theo: python main.py  (chay ung dung web)")


if __name__ == "__main__":
    main()
