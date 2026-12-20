import json
import random
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

SEED = 42
random.seed(SEED)
np.random.seed(SEED)

HERE = Path(__file__).resolve().parent
DATA_DIR = HERE / "MachineLearningCVE"
OUT_DIR = HERE / "results" / "task1"
OUT_DIR.mkdir(parents=True, exist_ok=True)

LOG_LINES = []


def log(*args):
    msg = " ".join(str(a) for a in args)
    print(msg)
    LOG_LINES.append(msg)


def log_table(title, df):
    log(f"\n=== {title} ===")
    log(df.to_string())


def save_csv(df, name):
    df.to_csv(OUT_DIR / name)
    log(f"[saved] results/task1/{name}")


def nonzero(series):
    return series[series.gt(0)]


def main():
    files = sorted(DATA_DIR.glob("*.csv"))
    if not files:
        sys.exit(f"No CSV files found in {DATA_DIR}")
    log(f"Files found: {len(files)}")
    log(f"Seed: {SEED} | pandas {pd.__version__} | numpy {np.__version__}")

    parts = []
    for f in files:
        df = pd.read_csv(f, encoding="latin-1", low_memory=False)
        df.columns = df.columns.str.strip()
        num_cols = [c for c in df.columns if c != "Label"]
        df[num_cols] = df[num_cols].astype("float32")
        df["day"] = f.name.replace(".pcap_ISCX.csv", "")
        parts.append(df)
        log(f"  {f.name}: {len(df):,} rows")
    data = pd.concat(parts, ignore_index=True)
    del parts
    data["day"] = data["day"].astype("category")
    data["Label"] = data["Label"].astype("category")

    feature_cols = [c for c in data.columns if c not in ("Label", "day")]
    n_rows, n_features = len(data), len(feature_cols)
    data["is_attack"] = (data["Label"] != "BENIGN").astype("int8")
    log(f"\nRows: {n_rows:,} | Features: {n_features}")
    log(f"Memory: {data.memory_usage(deep=True).sum() / 1e9:.2f} GB")

    dist = (data.groupby(["day", "Label"], observed=True).size()
            .rename("rows").reset_index())
    log_table("Label distribution per day and label", dist)
    dist.to_csv(OUT_DIR / "label_distribution_per_day.csv", index=False)

    share = data.groupby("day", observed=True)["is_attack"].agg(rows="size", attacks="sum")
    share["benign"] = share["rows"] - share["attacks"]
    share["attack_%"] = (100 * share["attacks"] / share["rows"]).round(2)
    log_table("Benign vs attack per day", share)
    save_csv(share, "attack_share_per_day.csv")

    label_counts = data["Label"].value_counts()
    label_table = label_counts.to_frame("rows")
    label_table["percent"] = (100 * label_counts / n_rows).round(4)
    log_table("Rows per attack label", label_table)
    save_csv(label_table, "label_counts.csv")

    ax = share[["benign", "attacks"]].plot(kind="barh", stacked=True, figsize=(9, 4))
    ax.set_xlabel("Number of flows")
    ax.set_ylabel("Capture file (day)")
    ax.set_title("Benign vs attack flows per capture file")
    plt.tight_layout()
    plt.savefig(OUT_DIR / "label_distribution_per_day.png", dpi=150)
    plt.close()
    log("[saved] results/task1/label_distribution_per_day.png")

    dup_mask = data[feature_cols + ["Label"]].duplicated(keep="first")
    n_dup = int(dup_mask.sum())
    log(f"\nExact duplicate rows (extra copies): {n_dup:,} = {100 * n_dup / n_rows:.2f}% of all rows")
    dup_by_label = nonzero(data.loc[dup_mask, "Label"].value_counts())
    dup_by_day = nonzero(data.loc[dup_mask, "day"].value_counts())
    log_table("Duplicates per label", dup_by_label.to_frame("duplicate rows"))
    log_table("Duplicates per day", dup_by_day.to_frame("duplicate rows"))
    save_csv(dup_by_label.to_frame("duplicate_rows"), "duplicates_per_label.csv")
    save_csv(dup_by_day.to_frame("duplicate_rows"), "duplicates_per_day.csv")

    row_hash = pd.util.hash_pandas_object(data[feature_cols], index=False)
    tmp = pd.DataFrame({"h": row_hash.to_numpy(),
                        "Label": data["Label"].astype(str).to_numpy()})
    n_labels = tmp.groupby("h")["Label"].nunique()
    conf_hashes = n_labels[n_labels.gt(1)].index
    conf_mask = tmp["h"].isin(conf_hashes)
    n_conf_groups = int(len(conf_hashes))
    n_conf_rows = int(conf_mask.sum())
    log(f"\nConflicting groups: {n_conf_groups:,} | rows involved: {n_conf_rows:,}")
    conf_by_label = tmp.loc[conf_mask, "Label"].value_counts()
    log_table("Rows in conflicting groups, per label", conf_by_label.to_frame("rows"))
    save_csv(conf_by_label.to_frame("rows"), "conflicts_per_label.csv")
    if n_conf_groups != 0:
        combos = (tmp[conf_mask].groupby("h")["Label"]
                  .agg(lambda s: " | ".join(sorted(set(s)))).value_counts())
        log_table("Most common label conflicts (top 10)", combos.head(10).to_frame("groups"))
        save_csv(combos.to_frame("groups"), "conflict_label_pairs.csv")
    del tmp, row_hash

    X = data[feature_cols]
    nan_per_col = X.isna().sum()
    inf_per_col = np.isinf(X).sum()
    n_nan, n_inf = int(nan_per_col.sum()), int(inf_per_col.sum())
    bad_cols = pd.DataFrame({"NaN": nan_per_col, "Inf": inf_per_col})
    bad_cols = bad_cols[(bad_cols["NaN"] + bad_cols["Inf"]).gt(0)]
    log_table("NaN / Infinity per column", bad_cols)
    save_csv(bad_cols, "nan_inf_per_column.csv")

    bad_row = X.isna().any(axis=1) | np.isinf(X).any(axis=1)
    n_bad_rows = int(bad_row.sum())
    log(f"\nRows with NaN or Inf: {n_bad_rows:,}")
    bad_by_day = nonzero(data.loc[bad_row, "day"].value_counts())
    bad_by_label = nonzero(data.loc[bad_row, "Label"].value_counts())
    log_table("Rows with NaN/Inf per day", bad_by_day.to_frame("rows"))
    log_table("Rows with NaN/Inf per label", bad_by_label.to_frame("rows"))
    save_csv(bad_by_day.to_frame("rows"), "nan_inf_rows_per_day.csv")
    save_csv(bad_by_label.to_frame("rows"), "nan_inf_rows_per_label.csv")

    neg_per_col = X.lt(0).sum()
    neg_cols = nonzero(neg_per_col)
    log_table("Negative values per column (all columns)", neg_cols.to_frame("negative values"))
    save_csv(neg_cols.to_frame("negative_values"), "negative_values_per_column.csv")

    keywords = ["Duration", "IAT", "Header Length", "Packets/s", "Bytes/s"]
    impossible = [c for c in neg_cols.index if any(k in c for k in keywords)]
    log("\nImpossible-negative columns:", impossible)
    if impossible:
        neg_row = X[impossible].lt(0).any(axis=1)
        n_neg = int(neg_per_col[impossible].sum())
    else:
        neg_row = pd.Series(False, index=data.index)
        n_neg = 0
    n_neg_rows = int(neg_row.sum())
    log(f"Negative values in those columns: {n_neg:,} in {n_neg_rows:,} rows")
    neg_by_day = nonzero(data.loc[neg_row, "day"].value_counts())
    neg_by_label = nonzero(data.loc[neg_row, "Label"].value_counts())
    log_table("Rows with impossible negatives per day", neg_by_day.to_frame("rows"))
    log_table("Rows with impossible negatives per label", neg_by_label.to_frame("rows"))
    save_csv(neg_by_day.to_frame("rows"), "negatives_rows_per_day.csv")
    save_csv(neg_by_label.to_frame("rows"), "negatives_rows_per_label.csv")

    nunique = X.nunique(dropna=True)
    constant_cols = nunique[nunique.le(1)].index.tolist()
    log(f"\n{len(constant_cols)} constant columns: {constant_cols}")
    pd.Series(constant_cols, name="constant_column").to_csv(
        OUT_DIR / "constant_columns.csv", index=False)

    check_cols = [c for c in feature_cols if c not in constant_cols]
    arrays = {c: X[c].to_numpy() for c in check_cols}
    identical_pairs = []
    for i, a in enumerate(check_cols):
        for b in check_cols[i + 1:]:
            if (np.array_equal(arrays[a][:2000], arrays[b][:2000], equal_nan=True)
                    and np.array_equal(arrays[a], arrays[b], equal_nan=True)):
                identical_pairs.append((a, b))
    log(f"\n{len(identical_pairs)} identical column pairs:")
    for p in identical_pairs:
        log("  ", p)
    pd.DataFrame(identical_pairs, columns=["column_a", "column_b"]).to_csv(
        OUT_DIR / "identical_columns.csv", index=False)

    labels = sorted(data["Label"].astype(str).unique())
    log("\nLabel strings (repr):")
    for lab in labels:
        log("  ", repr(lab))
    broken = [x for x in labels if not x.isascii() or x != x.strip()]
    n_broken_rows = int(data["Label"].isin(broken).sum())
    log("Labels with encoding/space problems:", [repr(b) for b in broken])
    log("Rows affected:", n_broken_rows)
    pd.DataFrame({"label_repr": [repr(x) for x in labels],
                  "broken": [x in broken for x in labels]}).to_csv(
        OUT_DIR / "label_strings.csv", index=False)

    audit = pd.DataFrame([
        ["Size", f"{n_rows:,} rows, {n_features} features, {data['day'].nunique()} files",
         "Large enough; needs float32 and care with memory."],
        ["Class balance", f"{100 * data['is_attack'].mean():.1f}% attack flows",
         "Imbalanced: accuracy is misleading, use PR-AUC."],
        ["Exact duplicates", f"{n_dup:,} rows ({100 * n_dup / n_rows:.2f}%)",
         "Must be removed BEFORE splitting, otherwise copies leak into test."],
        ["Conflicting duplicates", f"{n_conf_groups:,} groups, {n_conf_rows:,} rows",
         "Same features, different labels: label noise, must be handled."],
        ["NaN values", f"{n_nan:,} cells", "Need imputation fitted on train only."],
        ["Infinity values", f"{n_inf:,} cells in {n_bad_rows:,} rows",
         "Need replacement before scaling."],
        ["Impossible negatives", f"{n_neg:,} values in {n_neg_rows:,} rows",
         "Invalid values: clip or flag, decision in Task 2."],
        ["Constant columns", f"{len(constant_cols)}: {', '.join(constant_cols)}",
         "No information, remove."],
        ["Identical columns", f"{len(identical_pairs)} pairs",
         "Redundant, remove one of each pair."],
        ["Label encoding", f"{len(broken)} broken labels, {n_broken_rows:,} rows",
         "Repair strings before use."],
    ], columns=["Finding", "Result", "Conclusion"])
    pd.set_option("display.max_colwidth", 200)
    log_table("AUDIT TABLE", audit)
    audit.to_csv(OUT_DIR / "audit_table.csv", index=False)
    log("[saved] results/task1/audit_table.csv")

    summary = {
        "seed": SEED, "rows": n_rows, "features": n_features,
        "exact_duplicates": n_dup, "conflicting_groups": n_conf_groups,
        "conflicting_rows": n_conf_rows, "nan_cells": n_nan, "inf_cells": n_inf,
        "rows_with_nan_or_inf": n_bad_rows, "impossible_negative_values": n_neg,
        "rows_with_impossible_negatives": n_neg_rows,
        "impossible_negative_columns": impossible,
        "constant_columns": constant_cols,
        "identical_column_pairs": [list(p) for p in identical_pairs],
        "broken_labels": [repr(b) for b in broken],
    }
    (OUT_DIR / "summary.json").write_text(json.dumps(summary, indent=2))
    log("[saved] results/task1/summary.json")

    (OUT_DIR / "log.txt").write_text("\n".join(LOG_LINES), encoding="utf-8")
    print("[saved] results/task1/log.txt")
    print("\nDone.")


if __name__ == "__main__":
    main()