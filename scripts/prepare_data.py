"""
scripts/prepare_data.py
-----------------------
Script chuẩn bị dữ liệu:
  1. Gộp train_data.csv + val_data.csv thành dataset thống nhất
  2. Tiền xử lý văn bản (preprocess_dataframe)
  3. Chia lại 70/15/15 có stratify
  4. Lưu vào data/processed/

Chạy: python scripts/prepare_data.py
(Chạy 1 lần trước khi train)
"""

import os
import sys
import time

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import pandas as pd
from sklearn.model_selection import train_test_split

from src.preprocess import preprocess_dataframe

PROCESSED_DIR = os.path.join(BASE_DIR, "data", "processed")
DATA_RAW_DIR = os.path.join(BASE_DIR, "data_raw")

RANDOM_SEED = 42


def main():
    os.makedirs(PROCESSED_DIR, exist_ok=True)

    print("\n" + "="*60)
    print("  CHUAN BI DU LIEU - Hop nhat & Phan chia Tap")
    print("="*60)

    # --- 1. Đọc dữ liệu gốc ---
    train_raw = pd.read_csv(os.path.join(DATA_RAW_DIR, "train_data.csv"))
    val_raw   = pd.read_csv(os.path.join(DATA_RAW_DIR, "val_data.csv"))
    print(f"\n[1] Du lieu goc:")
    print(f"    train_data.csv: {len(train_raw):,} mau")
    print(f"    val_data.csv:   {len(val_raw):,} mau")

    # --- 2. Gộp toàn bộ ---
    all_df = pd.concat([train_raw, val_raw], ignore_index=True)
    print(f"\n[2] Sau hop nhat: {len(all_df):,} mau")
    overlap_check = all_df["content"].duplicated().sum()
    print(f"    Trung lap noi bo (content): {overlap_check:,} mau")

    # --- 3. Tiền xử lý + Khử trùng lặp ---
    print(f"\n[3] Bat dau tien xu ly van ban...")
    t0 = time.time()
    df_clean = preprocess_dataframe(
        all_df, content_col="content", label_col="label",
        tokenize=True, verbose=True
    )
    elapsed = time.time() - t0
    print(f"    Thoi gian tien xu ly: {elapsed:.1f}s")
    print(f"    So mau sau tien xu ly: {len(df_clean):,}")
    print(f"    - Tin that (0): {(df_clean['label']==0).sum():,}")
    print(f"    - Tin gia  (1): {(df_clean['label']==1).sum():,}")

    # --- 4. Chia tập 70/15/15 có stratify ---
    print(f"\n[4] Chia tap du lieu (70/15/15, stratify=label)...")
    X = df_clean["content_clean"]
    y = df_clean["label"]

    # Chia Train(70%) vs Temp(30%)
    X_train, X_temp, y_train, y_temp = train_test_split(
        X, y, test_size=0.30, random_state=RANDOM_SEED, stratify=y
    )
    # Chia Temp(30%) thành Val(15%) + Test(15%)
    X_val, X_test, y_val, y_test = train_test_split(
        X_temp, y_temp, test_size=0.50, random_state=RANDOM_SEED, stratify=y_temp
    )

    print(f"    Train: {len(X_train):,} mau "
          f"(Real: {(y_train==0).sum():,}, Fake: {(y_train==1).sum():,})")
    print(f"    Val:   {len(X_val):,} mau "
          f"(Real: {(y_val==0).sum():,}, Fake: {(y_val==1).sum():,})")
    print(f"    Test:  {len(X_test):,} mau "
          f"(Real: {(y_test==0).sum():,}, Fake: {(y_test==1).sum():,})")

    # --- 5. Kiểm tra không có rò rỉ dữ liệu ---
    print(f"\n[5] Kiem tra ro ri du lieu...")
    train_set = set(X_train.values)
    val_set   = set(X_val.values)
    test_set  = set(X_test.values)
    tv_overlap = len(train_set & val_set)
    tt_overlap = len(train_set & test_set)
    vt_overlap = len(val_set & test_set)
    print(f"    Train ∩ Val:  {tv_overlap} mau (phai = 0)")
    print(f"    Train ∩ Test: {tt_overlap} mau (phai = 0)")
    print(f"    Val ∩ Test:   {vt_overlap} mau (phai = 0)")
    if tv_overlap + tt_overlap + vt_overlap > 0:
        print("    ⚠ CANH BAO: Phat hien ro ri du lieu!")
    else:
        print("    ✓ Khong co ro ri du lieu!")

    # --- 6. Lưu file ---
    print(f"\n[6] Luu tap du lieu vao data/processed/...")

    train_out = pd.DataFrame({"content_clean": X_train, "label": y_train})
    val_out   = pd.DataFrame({"content_clean": X_val,   "label": y_val})
    test_out  = pd.DataFrame({"content_clean": X_test,  "label": y_test})

    train_out.to_csv(os.path.join(PROCESSED_DIR, "train.csv"), index=False, encoding="utf-8")
    val_out.to_csv(  os.path.join(PROCESSED_DIR, "val.csv"),   index=False, encoding="utf-8")
    test_out.to_csv( os.path.join(PROCESSED_DIR, "test.csv"),  index=False, encoding="utf-8")

    # Lưu thêm metadata
    meta = {
        "total_raw": len(all_df),
        "total_clean": len(df_clean),
        "train_size": len(X_train),
        "val_size": len(X_val),
        "test_size": len(X_test),
        "train_real": int((y_train==0).sum()),
        "train_fake": int((y_train==1).sum()),
        "val_real": int((y_val==0).sum()),
        "val_fake": int((y_val==1).sum()),
        "test_real": int((y_test==0).sum()),
        "test_fake": int((y_test==1).sum()),
        "random_seed": RANDOM_SEED,
    }
    import json
    with open(os.path.join(PROCESSED_DIR, "metadata.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    print(f"    ✓ data/processed/train.csv  ({len(train_out):,} mau)")
    print(f"    ✓ data/processed/val.csv    ({len(val_out):,} mau)")
    print(f"    ✓ data/processed/test.csv   ({len(test_out):,} mau)")
    print(f"    ✓ data/processed/metadata.json")
    print(f"\n✓ Chuan bi du lieu hoan tat!\n")


if __name__ == "__main__":
    main()
