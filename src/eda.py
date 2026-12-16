"""
src/eda.py
----------
Module Khám phá Dữ liệu (EDA - Exploratory Data Analysis).
Xuất thống kê và biểu đồ vào thư mục data/reports/.

Chạy độc lập: python src/eda.py
"""

import os
import sys

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import warnings
warnings.filterwarnings("ignore")

import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")  # Không hiển thị cửa sổ GUI
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import seaborn as sns

REPORTS_DIR = os.path.join(BASE_DIR, "data", "reports")
DATA_RAW_DIR = os.path.join(BASE_DIR, "data_raw")

# --- Cấu hình font hiển thị (tránh lỗi tiếng Việt trên Windows) ---
plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.unicode_minus"] = False
LABEL_MAP = {0: "Tin that (0)", 1: "Tin gia (1)"}
COLORS = {0: "#2ecc71", 1: "#e74c3c"}  # Xanh lá = thật, Đỏ = giả


def ensure_reports_dir():
    os.makedirs(REPORTS_DIR, exist_ok=True)


def load_raw_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Đọc dữ liệu gốc từ data_raw/."""
    train_path = os.path.join(DATA_RAW_DIR, "train_data.csv")
    val_path = os.path.join(DATA_RAW_DIR, "val_data.csv")

    if not os.path.exists(train_path):
        raise FileNotFoundError(f"Khong tim thay: {train_path}")
    if not os.path.exists(val_path):
        raise FileNotFoundError(f"Khong tim thay: {val_path}")

    train_df = pd.read_csv(train_path)
    val_df = pd.read_csv(val_path)
    return train_df, val_df


def print_basic_stats(train_df: pd.DataFrame, val_df: pd.DataFrame):
    """In thống kê cơ bản về dataset gốc."""
    print("\n" + "="*60)
    print("  KHÁM PHÁ DỮ LIỆU (EDA) - ViFN V2 Dataset")
    print("="*60)

    for name, df in [("TRAINING SET (train_data.csv)", train_df),
                      ("VALIDATION SET (val_data.csv)", val_df)]:
        print(f"\n--- {name} ---")
        print(f"  So mau tong:    {len(df):,}")
        print(f"  So cot:         {len(df.columns)}")
        print(f"  Cac cot:        {list(df.columns)}")
        print(f"  Gia tri null:")
        for col in df.columns:
            null_count = df[col].isnull().sum()
            print(f"    - {col}: {null_count:,}")
        print(f"  Phan bo nhan:")
        vc = df["label"].value_counts().sort_index()
        for lbl, cnt in vc.items():
            pct = cnt / len(df) * 100
            lname = LABEL_MAP.get(lbl, str(lbl))
            print(f"    - {lname}: {cnt:,} ({pct:.1f}%)")
        print(f"  Trung lap noi bo (content): {df['content'].duplicated().sum():,}")

    # Kiểm tra rò rỉ dữ liệu
    overlap = set(train_df["content"].dropna()) & set(val_df["content"].dropna())
    print(f"\n--- KIEM TRA RO RI DU LIEU ---")
    print(f"  Mau trung lap giua train va val: {len(overlap):,}")
    print(f"  → Can hop nhat va chia lai de tranh data leakage!")

    # Thống kê độ dài văn bản
    print(f"\n--- DO DAI VAN BAN (ky tu) ---")
    all_df = pd.concat([train_df, val_df], ignore_index=True)
    lengths = all_df["content"].dropna().str.len()
    print(f"  Min:    {lengths.min():,}")
    print(f"  Max:    {lengths.max():,}")
    print(f"  Mean:   {lengths.mean():,.0f}")
    print(f"  Median: {lengths.median():,.0f}")
    print(f"  Std:    {lengths.std():,.0f}")

    # Phân tích sự cân bằng giữa hai lớp (trước & sau khử trùng thô)
    print(f"\n--- PHAN TICH SU CAN BANG HAI LOP ---")
    raw_vc = all_df["label"].value_counts().sort_index()
    dedup_df = all_df.dropna(subset=["content", "label"]).drop_duplicates(subset=["content"])
    dedup_vc = dedup_df["label"].value_counts().sort_index()
    print(
        f"  Truoc khu trung (n={len(all_df):,}): "
        f"Tin that = {raw_vc.get(0, 0):,} ({raw_vc.get(0, 0)/len(all_df)*100:.1f}%) | "
        f"Tin gia = {raw_vc.get(1, 0):,} ({raw_vc.get(1, 0)/len(all_df)*100:.1f}%)"
    )
    print(
        f"  Sau khu trung tho (n={len(dedup_df):,}): "
        f"Tin that = {dedup_vc.get(0, 0):,} ({dedup_vc.get(0, 0)/len(dedup_df)*100:.1f}%) | "
        f"Tin gia = {dedup_vc.get(1, 0):,} ({dedup_vc.get(1, 0)/len(dedup_df)*100:.1f}%)"
    )
    print("  → Nhan xet: Du lieu goc gan nhu can bang 50/50, nhung lop Tin gia bi trung lap")
    print("    nhieu hon nen sau khu trung co do lech lop (~66% Tin that / ~34% Tin gia).")
    print("    Do do can chia tap voi stratify=label va chon mo hinh theo F1-macro.")

    # Hiển thị một số mẫu tin thật và tin giả
    print(f"\n--- MOT SO MAU DU LIEU MINH HOA ---")
    for lbl in [0, 1]:
        lname = LABEL_MAP.get(lbl, str(lbl))
        print(f"\n  [{lname}]:")
        samples = dedup_df[dedup_df["label"] == lbl]["content"].head(2)
        for idx, text in enumerate(samples, start=1):
            snippet = " ".join(str(text).split())[:160]
            print(f"    Mau {idx}: {snippet}...")
    print("="*60)


def plot_label_distribution(train_df: pd.DataFrame, val_df: pd.DataFrame):
    """Biểu đồ phân bố nhãn cho từng tập dữ liệu gốc."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5))
    fig.suptitle("Phan bo nhan du lieu goc (ViFN V2)", fontsize=14, fontweight="bold")

    for ax, (name, df) in zip(axes, [("Train Set", train_df), ("Validation Set", val_df)]):
        vc = df["label"].value_counts().sort_index()
        labels_text = [LABEL_MAP.get(l, str(l)) for l in vc.index]
        colors = [COLORS.get(l, "#95a5a6") for l in vc.index]
        bars = ax.bar(labels_text, vc.values, color=colors, edgecolor="white",
                      linewidth=1.5, width=0.5)
        ax.set_title(f"{name} (n={len(df):,})", fontsize=12)
        ax.set_ylabel("So luong mau")
        ax.set_ylim(0, max(vc.values) * 1.2)
        for bar, val in zip(bars, vc.values):
            pct = val / len(df) * 100
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 10,
                    f"{val:,}\n({pct:.1f}%)", ha="center", va="bottom", fontsize=10)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "01_label_distribution.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 01_label_distribution.png")


def plot_text_length_distribution(train_df: pd.DataFrame, val_df: pd.DataFrame):
    """Biểu đồ phân bố độ dài văn bản (histogram + boxplot)."""
    all_df = pd.concat([
        train_df.assign(split="Train"),
        val_df.assign(split="Validation")
    ], ignore_index=True)
    all_df["text_length"] = all_df["content"].str.len()

    fig, axes = plt.subplots(1, 2, figsize=(14, 5))
    fig.suptitle("Phan bo do dai van ban (ky tu)", fontsize=14, fontweight="bold")

    # Histogram theo nhãn
    ax = axes[0]
    for lbl, grp in all_df.groupby("label"):
        ax.hist(grp["text_length"].clip(upper=5000), bins=50, alpha=0.6,
                label=LABEL_MAP.get(lbl, str(lbl)), color=COLORS.get(lbl, "gray"))
    ax.set_xlabel("Do dai (ky tu, gioi han 5000)")
    ax.set_ylabel("So luong mau")
    ax.set_title("Histogram do dai theo nhan")
    ax.legend()
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    # Boxplot theo nhãn
    ax = axes[1]
    data_by_label = [
        all_df[all_df["label"] == lbl]["text_length"].clip(upper=10000).values
        for lbl in sorted(all_df["label"].unique())
    ]
    bp = ax.boxplot(data_by_label, patch_artist=True, notch=False,
                    medianprops=dict(color="black", linewidth=2))
    for patch, lbl in zip(bp["boxes"], sorted(all_df["label"].unique())):
        patch.set_facecolor(COLORS.get(lbl, "gray"))
        patch.set_alpha(0.7)
    ax.set_xticklabels([LABEL_MAP.get(l, str(l)) for l in sorted(all_df["label"].unique())])
    ax.set_ylabel("Do dai (ky tu, gioi han 10000)")
    ax.set_title("Boxplot do dai theo nhan")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "02_text_length_distribution.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 02_text_length_distribution.png")


def plot_combined_label_pie(train_df: pd.DataFrame, val_df: pd.DataFrame):
    """Biểu đồ tròn tỷ lệ nhãn tổng hợp."""
    all_df = pd.concat([train_df, val_df], ignore_index=True)
    vc = all_df["label"].value_counts().sort_index()

    fig, ax = plt.subplots(figsize=(7, 7))
    labels_text = [LABEL_MAP.get(l, str(l)) for l in vc.index]
    colors = [COLORS.get(l, "#95a5a6") for l in vc.index]
    wedges, texts, autotexts = ax.pie(
        vc.values, labels=labels_text, colors=colors,
        autopct="%1.1f%%", startangle=90,
        textprops={"fontsize": 12},
        wedgeprops={"edgecolor": "white", "linewidth": 2}
    )
    for at in autotexts:
        at.set_fontsize(13)
        at.set_fontweight("bold")
    ax.set_title(f"Ty le nhan tong hop (n={len(all_df):,})",
                 fontsize=14, fontweight="bold", pad=20)

    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "03_label_pie_combined.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 03_label_pie_combined.png")


def plot_text_length_stats_by_label(train_df: pd.DataFrame, val_df: pd.DataFrame):
    """Biểu đồ so sánh thống kê độ dài theo nhãn (mean, median, max)."""
    all_df = pd.concat([train_df, val_df], ignore_index=True)
    all_df["text_length"] = all_df["content"].str.len()

    stats = all_df.groupby("label")["text_length"].agg(["mean", "median", "max", "min"])
    stats.index = [LABEL_MAP.get(i, str(i)) for i in stats.index]

    fig, ax = plt.subplots(figsize=(10, 5))
    x = np.arange(len(stats))
    width = 0.2
    metrics = ["mean", "median", "max", "min"]
    metric_colors = ["#3498db", "#e67e22", "#e74c3c", "#2ecc71"]
    metric_labels = ["Trung binh", "Trung vi", "Max", "Min"]

    for i, (metric, color, label) in enumerate(zip(metrics, metric_colors, metric_labels)):
        ax.bar(x + i * width, stats[metric], width, label=label, color=color, alpha=0.8)

    ax.set_xticks(x + width * 1.5)
    ax.set_xticklabels(stats.index, fontsize=11)
    ax.set_ylabel("Do dai van ban (ky tu)")
    ax.set_title("Thong ke do dai van ban theo nhan", fontsize=13, fontweight="bold")
    ax.legend()
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    plt.tight_layout()
    out = os.path.join(REPORTS_DIR, "04_length_stats_by_label.png")
    plt.savefig(out, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"  → Luu bieu do: 04_length_stats_by_label.png")


def run_eda():
    """Hàm chính chạy toàn bộ EDA."""
    ensure_reports_dir()

    print("\nDang tai du lieu goc...")
    train_df, val_df = load_raw_data()

    # In thống kê văn bản
    print_basic_stats(train_df, val_df)

    # Vẽ biểu đồ
    print("\nDang tao bieu do EDA...")
    plot_label_distribution(train_df, val_df)
    plot_text_length_distribution(train_df, val_df)
    plot_combined_label_pie(train_df, val_df)
    plot_text_length_stats_by_label(train_df, val_df)

    print(f"\n✓ EDA hoan tat! Bieu do luu tai: data/reports/")

    return train_df, val_df


if __name__ == "__main__":
    run_eda()
