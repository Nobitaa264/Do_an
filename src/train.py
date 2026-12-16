"""
src/train.py
------------
Huấn luyện mô hình TF-IDF + Multinomial Naive Bayes.

Quy trình:
  1. Đọc dữ liệu đã tiền xử lý từ data/processed/
  2. Thử nghiệm lưới tham số trên tập Validation
  3. Chọn cấu hình tốt nhất theo F1-macro
  4. Lưu mô hình tốt nhất vào models/

Lưu ý:
  - TF-IDF chỉ fit trên tập TRAIN
  - Tập TEST không được dùng trong quá trình lựa chọn tham số
  - Tiêu chí chọn: F1-macro (cân bằng cả 2 lớp), không chỉ Accuracy

Chạy: python src/train.py
"""

import os
import sys
import json
import time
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

from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.naive_bayes import MultinomialNB
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score
)

PROCESSED_DIR = os.path.join(BASE_DIR, "data", "processed")
MODELS_DIR    = os.path.join(BASE_DIR, "models")
REPORTS_DIR   = os.path.join(BASE_DIR, "data", "reports")
RANDOM_SEED   = 42

# --- Lưới tham số thử nghiệm ---
PARAM_GRID = {
    "max_features": [5000, 10000, 20000],
    "ngram_range":  [(1, 1), (1, 2)],
    "min_df":       [1, 2, 3],
    "alpha":        [0.1, 0.3, 0.5, 1.0, 2.0],
}


def load_splits():
    """Đọc 3 tập dữ liệu đã xử lý."""
    for fname in ["train.csv", "val.csv", "test.csv"]:
        fpath = os.path.join(PROCESSED_DIR, fname)
        if not os.path.exists(fpath):
            raise FileNotFoundError(
                f"Khong tim thay {fpath}. "
                "Chay 'python scripts/prepare_data.py' truoc."
            )
    train = pd.read_csv(os.path.join(PROCESSED_DIR, "train.csv"))
    val   = pd.read_csv(os.path.join(PROCESSED_DIR, "val.csv"))
    test  = pd.read_csv(os.path.join(PROCESSED_DIR, "test.csv"))
    return train, val, test


def evaluate_config(X_train_vec, y_train, X_val_vec, y_val, alpha: float) -> dict:
    """Huấn luyện MNB với alpha và đánh giá trên Val."""
    clf = MultinomialNB(alpha=alpha)
    clf.fit(X_train_vec, y_train)
    y_pred = clf.predict(X_val_vec)
    return {
        "accuracy":  accuracy_score(y_val, y_pred),
        "precision": precision_score(y_val, y_pred, average="macro", zero_division=0),
        "recall":    recall_score(y_val, y_pred, average="macro", zero_division=0),
        "f1_macro":  f1_score(y_val, y_pred, average="macro", zero_division=0),
        "f1_fake":   f1_score(y_val, y_pred, average=None, zero_division=0)[1]
                     if 1 in np.unique(y_val) else 0.0,
        "model":     clf,
    }


def grid_search(X_train, y_train, X_val, y_val):
    """
    Tìm kiếm tham số tốt nhất trên lưới.
    TF-IDF chỉ fit trên X_train, transform X_val.
    Tiêu chí: F1-macro tốt nhất trên Val.
    """
    results = []
    total = (len(PARAM_GRID["max_features"]) *
             len(PARAM_GRID["ngram_range"]) *
             len(PARAM_GRID["min_df"]) *
             len(PARAM_GRID["alpha"]))

    print(f"\n  Tong so cau hinh can thu: {total}")
    count = 0

    for max_feat in PARAM_GRID["max_features"]:
        for ngram in PARAM_GRID["ngram_range"]:
            for min_df in PARAM_GRID["min_df"]:
                # Fit TF-IDF CHỈ trên tập Train
                tfidf = TfidfVectorizer(
                    max_features=max_feat,
                    ngram_range=ngram,
                    min_df=min_df,
                    sublinear_tf=True,
                    analyzer="word",
                )
                X_train_vec = tfidf.fit_transform(X_train)
                X_val_vec   = tfidf.transform(X_val)

                for alpha in PARAM_GRID["alpha"]:
                    count += 1
                    res = evaluate_config(X_train_vec, y_train, X_val_vec, y_val, alpha)
                    results.append({
                        "max_features": max_feat,
                        "ngram_range":  str(ngram),
                        "min_df":       min_df,
                        "alpha":        alpha,
                        "accuracy":     round(res["accuracy"], 4),
                        "precision":    round(res["precision"], 4),
                        "recall":       round(res["recall"], 4),
                        "f1_macro":     round(res["f1_macro"], 4),
                        "f1_fake":      round(res["f1_fake"], 4),
                        "_tfidf":       tfidf,
                        "_model":       res["model"],
                    })
                    if count % 10 == 0 or count == total:
                        print(f"    [{count:3d}/{total}] max_feat={max_feat}, "
                              f"ngram={ngram}, min_df={min_df}, alpha={alpha:.1f} → "
                              f"F1={res['f1_macro']:.4f}, Acc={res['accuracy']:.4f}")

    return results


def save_experiment_table(results: list, path: str):
    """Lưu bảng kết quả thực nghiệm (không có cột object)."""
    table_rows = []
    for r in results:
        row = {k: v for k, v in r.items() if not k.startswith("_")}
        table_rows.append(row)
    df = pd.DataFrame(table_rows).sort_values("f1_macro", ascending=False)
    df.to_csv(path, index=False, encoding="utf-8")
    return df


def plot_top_configs(results_df: pd.DataFrame, top_n: int = 20):
    """Biểu đồ top N cấu hình tốt nhất theo F1-macro."""
    df_top = results_df.head(top_n).reset_index(drop=True)
    df_top["config"] = df_top.apply(
        lambda r: f"mf={r['max_features']//1000}k|ng={r['ngram_range']}|"
                  f"md={r['min_df']}|a={r['alpha']}", axis=1
    )

    fig, ax = plt.subplots(figsize=(14, 6))
    bars = ax.barh(df_top["config"][::-1], df_top["f1_macro"][::-1],
                   color="#3498db", alpha=0.8)
    ax.set_xlabel("F1-macro (Validation)")
    ax.set_title(f"Top {top_n} cau hinh theo F1-macro", fontweight="bold")
    ax.set_xlim(df_top["f1_macro"].min() - 0.02, 1.0)
    for bar, val in zip(bars, df_top["f1_macro"][::-1]):
        ax.text(bar.get_width() + 0.002, bar.get_y() + bar.get_height()/2,
                f"{val:.4f}", va="center", fontsize=8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "05_top_configs_f1.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 05_top_configs_f1.png")


def plot_alpha_vs_metrics(results: list):
    """Biểu đồ ảnh hưởng của alpha đến F1-macro (với cấu hình TF-IDF tốt nhất)."""
    # Lấy cấu hình TF-IDF tốt nhất (theo F1-macro trung bình qua các alpha)
    df = pd.DataFrame([{k: v for k, v in r.items() if not k.startswith("_")} for r in results])
    best_tfidf = df.groupby(["max_features", "ngram_range", "min_df"])["f1_macro"].mean().idxmax()
    mf, ng, md = best_tfidf

    df_filtered = df[
        (df["max_features"] == mf) &
        (df["ngram_range"] == ng) &
        (df["min_df"] == md)
    ].sort_values("alpha")

    fig, ax = plt.subplots(figsize=(8, 5))
    ax.plot(df_filtered["alpha"], df_filtered["f1_macro"],  "o-", label="F1-macro",  color="#3498db", lw=2)
    ax.plot(df_filtered["alpha"], df_filtered["accuracy"],  "s-", label="Accuracy",  color="#2ecc71", lw=2)
    ax.plot(df_filtered["alpha"], df_filtered["precision"], "^-", label="Precision", color="#e67e22", lw=2)
    ax.plot(df_filtered["alpha"], df_filtered["recall"],    "D-", label="Recall",    color="#e74c3c", lw=2)
    ax.set_xlabel("Alpha (Laplace smoothing)")
    ax.set_ylabel("Diem so")
    ax.set_title(f"Anh huong cua Alpha\n(max_features={mf}, ngram={ng}, min_df={md})",
                 fontweight="bold")
    ax.legend()
    ax.grid(axis="y", alpha=0.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "06_alpha_vs_metrics.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 06_alpha_vs_metrics.png")


def main():
    os.makedirs(MODELS_DIR, exist_ok=True)
    os.makedirs(REPORTS_DIR, exist_ok=True)

    print("\n" + "="*60)
    print("  HUAN LUYEN MO HINH TF-IDF + Multinomial Naive Bayes")
    print("="*60)

    # --- 1. Đọc dữ liệu ---
    print("\n[1] Dang doc du lieu da xu ly...")
    train_df, val_df, test_df = load_splits()
    X_train, y_train = train_df["content_clean"].fillna(""), train_df["label"]
    X_val,   y_val   = val_df["content_clean"].fillna(""),   val_df["label"]
    print(f"    Train: {len(X_train):,}  |  Val: {len(X_val):,}  |  Test: {len(test_df):,}")

    # --- 2. Grid Search ---
    print(f"\n[2] Bat dau tim kiem tham so (Grid Search)...")
    t0 = time.time()
    results = grid_search(X_train, y_train, X_val, y_val)
    elapsed = time.time() - t0
    print(f"\n    Hoan tat tim kiem tham so trong {elapsed:.1f}s")

    # --- 3. Lưu bảng kết quả ---
    results_df = save_experiment_table(
        results,
        os.path.join(REPORTS_DIR, "experiment_results.csv")
    )
    print(f"\n[3] Luu bang ket qua thi nghiem: data/reports/experiment_results.csv")

    # --- 4. Chọn cấu hình tốt nhất ---
    best_full = max(results, key=lambda r: r["f1_macro"])
    best_row = {k: v for k, v in best_full.items() if not k.startswith("_")}

    print(f"\n[4] Cau hinh tot nhat (theo F1-macro tren Val):")
    print(f"    max_features : {best_row['max_features']:,}")
    print(f"    ngram_range  : {best_row['ngram_range']}")
    print(f"    min_df       : {best_row['min_df']}")
    print(f"    alpha        : {best_row['alpha']}")
    print(f"    F1-macro     : {best_row['f1_macro']:.4f}")
    print(f"    Accuracy     : {best_row['accuracy']:.4f}")
    print(f"    Precision    : {best_row['precision']:.4f}")
    print(f"    Recall       : {best_row['recall']:.4f}")

    best_tfidf = best_full["_tfidf"]
    best_model = best_full["_model"]

    # --- 5. Vẽ biểu đồ thực nghiệm ---
    print(f"\n[5] Dang ve bieu do ket qua thi nghiem...")
    plot_top_configs(results_df, top_n=20)
    plot_alpha_vs_metrics(results)

    # --- 6. Lưu mô hình ---
    tfidf_path = os.path.join(MODELS_DIR, "tfidf_vectorizer.joblib")
    model_path = os.path.join(MODELS_DIR, "nb_model.joblib")
    joblib.dump(best_tfidf, tfidf_path, compress=3)
    joblib.dump(best_model, model_path, compress=3)
    print(f"\n[6] Luu mo hinh:")
    print(f"    ✓ {tfidf_path}")
    print(f"    ✓ {model_path}")

    # --- 7. Lưu metrics cơ bản vào JSON (sẽ được cập nhật ở evaluate.py) ---
    metrics_basic = {
        "best_params": {
            "max_features": int(best_row["max_features"]),
            "ngram_range": best_row["ngram_range"],
            "min_df": int(best_row["min_df"]),
            "alpha": float(best_row["alpha"]),
        },
        "val_metrics": {
            "accuracy":  float(best_row["accuracy"]),
            "precision": float(best_row["precision"]),
            "recall":    float(best_row["recall"]),
            "f1_macro":  float(best_row["f1_macro"]),
        }
    }
    with open(os.path.join(MODELS_DIR, "metrics_basic.json"), "w", encoding="utf-8") as f:
        json.dump(metrics_basic, f, ensure_ascii=False, indent=2)

    print(f"\n✓ Huan luyen hoan tat!\n")
    print("  Tiep theo: python src/evaluate.py")


if __name__ == "__main__":
    main()
