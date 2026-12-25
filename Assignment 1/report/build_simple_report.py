#!/usr/bin/env python3
"""Simple Assignment 1 report with default Word styles and tables."""

from pathlib import Path

import joblib
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import torch
import torch.nn as nn
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image
from sklearn.metrics import ConfusionMatrixDisplay, precision_recall_curve

ROOT = Path(__file__).resolve().parent
RESULTS = ROOT.parent / "results"
SHOTS = ROOT / "screenshots"
BW = ROOT / "bw"
FIG1 = BW / "fig1_labels.png"
FIG2 = BW / "fig2_curves.png"
FIG3 = BW / "fig3_evaluation.png"
OUT = ROOT / "DLC_A1_report.docx"


class MLP(nn.Module):
    def __init__(self, in_dim, hidden=(128, 64), dropout=0.2):
        super().__init__()
        layers, d = [], in_dim
        for h in hidden:
            layers += [nn.Linear(d, h), nn.BatchNorm1d(h), nn.ReLU(), nn.Dropout(dropout)]
            d = h
        layers.append(nn.Linear(d, 1))
        self.net = nn.Sequential(*layers)

    def forward(self, x):
        return self.net(x).squeeze(1)


def paint_black(rPr):
    if rPr is None:
        return
    for child in list(rPr):
        if child.tag == qn("w:color"):
            rPr.remove(child)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "000000")
    rPr.append(color)


def paint_borders_black(element):
    if element is None:
        return
    for border in element.iter():
        if border.tag in {
            qn("w:top"),
            qn("w:left"),
            qn("w:bottom"),
            qn("w:right"),
            qn("w:insideH"),
            qn("w:insideV"),
        }:
            if qn("w:color") in border.attrib or qn("w:themeColor") in border.attrib:
                border.set(qn("w:color"), "000000")
                for attr in (qn("w:themeColor"), qn("w:themeTint"), qn("w:themeShade")):
                    if attr in border.attrib:
                        del border.attrib[attr]


def force_black(doc):
    for style in doc.styles:
        try:
            style.font.color.rgb = RGBColor(0, 0, 0)
        except Exception:
            pass
        rPr = style.element.find(qn("w:rPr"))
        if rPr is not None:
            paint_black(rPr)
        paint_borders_black(style.element)
    for para in doc.paragraphs:
        for run in para.runs:
            run.font.color.rgb = RGBColor(0, 0, 0)
            paint_black(run._element.get_or_add_rPr())
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        paint_black(run._element.get_or_add_rPr())


def to_gray(src, dest):
    Image.open(src).convert("L").convert("RGB").save(dest)


def mlp_scores(X):
    device = torch.device("cpu")
    model = MLP(X.shape[1]).to(device)
    state = torch.load(RESULTS / "task4" / "mlp_best.pt", map_location=device, weights_only=True)
    model.load_state_dict(state)
    model.eval()
    out = []
    with torch.no_grad():
        tensor = torch.from_numpy(X)
        for start in range(0, len(tensor), 8192):
            logits = model(tensor[start : start + 8192])
            out.append(torch.sigmoid(logits).cpu().numpy())
    return np.concatenate(out)


def make_bw_figures():
    BW.mkdir(exist_ok=True)
    plt.rcParams.update(
        {
            "axes.edgecolor": "black",
            "axes.labelcolor": "black",
            "xtick.color": "black",
            "ytick.color": "black",
            "text.color": "black",
            "figure.facecolor": "white",
            "axes.facecolor": "white",
            "savefig.facecolor": "white",
        }
    )

    share = pd.read_csv(RESULTS / "task1" / "attack_share_per_day.csv")
    fig, ax = plt.subplots(figsize=(9, 4))
    y = np.arange(len(share))
    ax.barh(y, share["benign"], color="white", edgecolor="black", hatch="///", label="benign")
    ax.barh(
        y,
        share["attacks"],
        left=share["benign"],
        color="0.35",
        edgecolor="black",
        hatch="...",
        label="attacks",
    )
    ax.set_yticks(y)
    ax.set_yticklabels(share["day"])
    ax.set_xlabel("Number of flows")
    ax.set_ylabel("Capture file (day)")
    ax.set_title("Benign vs attack flows per capture file")
    ax.legend()
    fig.tight_layout()
    fig.savefig(FIG1, dpi=150)
    plt.close(fig)

    hist = pd.read_csv(RESULTS / "task4" / "binary_42.csv")
    fig, ax = plt.subplots(1, 2, figsize=(11, 4))
    ax[0].plot(hist.epoch, hist.train_loss, color="black", linestyle="-", label="train")
    ax[0].plot(hist.epoch, hist.val_loss, color="0.35", linestyle="--", label="validation")
    ax[0].axvline(30, ls=":", c="black")
    ax[0].set_xlabel("Epoch")
    ax[0].set_ylabel("Weighted BCE loss")
    ax[0].set_title("Loss curves")
    ax[0].legend()
    ax[1].plot(hist.epoch, hist.val_pr_auc, color="black")
    ax[1].set_xlabel("Epoch")
    ax[1].set_ylabel("Validation PR-AUC")
    ax[1].set_title("Validation PR-AUC")
    fig.tight_layout()
    fig.savefig(FIG2, dpi=150)
    plt.close(fig)

    X_test = np.load(RESULTS / "task2" / "X_test.npy")
    y_test = np.load(RESULTS / "task2" / "y_test.npy")
    scores = {
        "LR": joblib.load(RESULTS / "task3" / "lr_final.joblib").predict_proba(X_test)[:, 1],
        "HGB": joblib.load(RESULTS / "task3" / "hgb_final.joblib").predict_proba(X_test)[:, 1],
        "MLP": mlp_scores(X_test),
    }
    pred = scores["MLP"] >= 0.8091925382614136
    fig, axes = plt.subplots(1, 2, figsize=(11, 4))
    ConfusionMatrixDisplay.from_predictions(
        y_test,
        pred,
        display_labels=["Benign", "Attack"],
        values_format="d",
        colorbar=False,
        cmap="Greys",
        ax=axes[0],
    )
    axes[0].set_title("MLP test flows")
    styles = {"LR": ("black", "-"), "HGB": ("0.35", "--"), "MLP": ("black", ":")}
    for name, p in scores.items():
        precision, recall, _ = precision_recall_curve(y_test, p)
        color, ls = styles[name]
        axes[1].plot(recall, precision, color=color, linestyle=ls, label=name)
    axes[1].set(xlabel="Recall", ylabel="Precision", title="Test precision-recall curves")
    axes[1].legend()
    fig.tight_layout()
    fig.savefig(FIG3, dpi=150)
    plt.close(fig)

    for src in sorted(SHOTS.glob("A*.png")):
        to_gray(src, BW / src.name)


def add_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for i, header in enumerate(headers):
        table.rows[0].cells[i].text = header
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row):
            table.rows[r].cells[c].text = str(value)
    doc.add_paragraph()
    return table


def add_picture(doc, path, width=6.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width))
    run.font.color.rgb = RGBColor(0, 0, 0)


def caption(doc, text):
    p = doc.add_paragraph(text)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in p.runs:
        run.italic = True
        run.font.size = Pt(10)


def build():
    make_bw_figures()
    doc = Document()
    force_black(doc)

    doc.add_heading("Leakage-Free Data Preparation and MLP-Based Intrusion Detection", 0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("Balmukhamed Binur, Yerkin Olzhas, Sansyzbaeva Aruzhan\n")
    p.add_run("Team Asian Ninjas, CS-2427, Astana IT University\n")
    p.add_run("240876, 241620, 241134")

    doc.add_heading("Abstract", 1)
    doc.add_paragraph(
        "A vendor claimed 99.9% accuracy on CIC-IDS2017. We built our own detector "
        "on the same data and checked what a realistic score looks like. The raw files "
        "have 2,830,743 flows and 78 features. We found 331,200 duplicate rows, 7,144 "
        "rows with the same features but different labels, missing and infinite values, "
        "impossible negatives, repeated columns and broken web-attack labels. After "
        "cleaning we kept 2,199,160 flows and split them 70/15/15 with no shared feature "
        "hashes. On the test set the MLP reached PR-AUC 0.9998, histogram gradient "
        "boosting 0.9990 and logistic regression 0.9766. The MLP missed 308 attacks and "
        "raised 270 false alarms. A naive split left 58,491 test rows with a copy in "
        "training. Accuracy near 99.9% is easy on this data and does not prove the "
        "detector is ready for a real SOC."
    )

    doc.add_heading("1. Introduction", 1)
    doc.add_paragraph(
        "We were asked to act as junior ML engineers in a company SOC. A vendor offered "
        "a neural intrusion detector and claimed 99.9% accuracy on CIC-IDS2017. Before "
        "anyone pays for that system, we needed our own model and a careful look at the data."
    )
    doc.add_paragraph(
        "On this dataset almost any model can reach 99% accuracy. Many published scores "
        "are too high because test flows, or exact copies of them, leaked into training. "
        "The assignment lists the usual problems: duplicate rows, conflicting labels, NaN "
        "and Infinity, repeated columns, Destination Port as a shortcut, and labelling "
        "errors reported by Engelen, Rimmer and Joosen [1]. Arp et al. also warn that "
        "security papers often leak information between train and test [2]."
    )
    doc.add_paragraph(
        "Our task is binary. BENIGN is 0 and every attack label is 1. We keep the original "
        "attack name so we can see which attacks the model misses. We trained an MLP in "
        "PyTorch and compared it with logistic regression and histogram gradient boosting. "
        "The main score is PR-AUC. We also ran a naive pipeline to see how a leaky setup "
        "changes the numbers."
    )

    doc.add_heading("2. Data", 1)
    doc.add_paragraph(
        "We used the eight MachineLearningCSV files from CIC-IDS2017. Each file is one "
        "capture session. We stripped spaces from column names, read the numeric columns "
        "as float32 and added a day column. The combined table has 2,830,743 rows and "
        "78 features. Memory use was about 0.89 GB. Figure 1 and Table 1 show how the "
        "labels sit across the week."
    )
    add_picture(doc, FIG1, 6.0)
    caption(doc, "Figure 1. Benign and attack flows in each capture file. The x-axis is the number of flows.")

    doc.add_paragraph("Table 1. Label counts in the raw data")
    add_table(
        doc,
        ["Label", "Rows", "%"],
        [
            ["BENIGN", "2,273,097", "80.30"],
            ["DoS Hulk", "231,073", "8.16"],
            ["PortScan", "158,930", "5.61"],
            ["DDoS", "128,027", "4.52"],
            ["DoS GoldenEye", "10,293", "0.36"],
            ["FTP-Patator", "7,938", "0.28"],
            ["SSH-Patator", "5,897", "0.21"],
            ["DoS slowloris", "5,796", "0.20"],
            ["DoS Slowhttptest", "5,499", "0.19"],
            ["Bot", "1,966", "0.07"],
            ["Web Attack Brute Force", "1,507", "0.05"],
            ["Web Attack XSS", "652", "0.02"],
            ["Infiltration", "36", "0.001"],
            ["Web Attack SQL Injection", "21", "0.001"],
            ["Heartbleed", "11", "0.0004"],
        ],
    )
    doc.add_paragraph(
        "Attacks are 19.7% of the raw rows. Monday has 529,918 flows and no attacks. "
        "Wednesday has 36.48% attacks, mostly DoS. Friday afternoon is more than half "
        "attack traffic because of PortScan and DDoS. Heartbleed, SQL Injection and "
        "Infiltration are rare, so we later report them as counts only."
    )

    doc.add_paragraph("Table 2. Audit findings")
    add_table(
        doc,
        ["Finding", "Result", "What we do next"],
        [
            ["Exact duplicates", "331,200 rows (11.70%)", "Remove before split"],
            ["Conflicting duplicates", "719 groups, 7,144 rows", "Drop the group"],
            ["NaN / Infinity", "1,358 NaN, 4,376 Inf", "Impute on train only"],
            ["Impossible negatives", "3,580 values, 2,926 rows", "Clip to 0"],
            ["Missing TCP windows", "2,442,741 values of -1", "Flag and impute"],
            ["Constant columns", "8 columns", "Drop on train"],
            ["Identical columns", "7 pairs", "Drop one of each"],
            ["Broken labels", "3 labels, 2,180 rows", "Repair the strings"],
        ],
    )
    doc.add_paragraph(
        "The duplicate count ignores the day column and keeps the label. Most extra copies "
        "are BENIGN, PortScan and DoS Hulk. The 719 conflicting groups are mostly BENIGN "
        "mixed with PortScan or DoS Hulk. NaN and Infinity sit only in Flow Bytes/s and "
        "Flow Packets/s. The -1 values in the TCP window columns are missing-value codes. "
        "The three web-attack labels contain a broken character, so we repaired them before "
        "any split. Screenshots of the audit are in Appendix A, Figures A1 to A3."
    )
    doc.add_paragraph(
        "Task 1 questions. The most dangerous problem for evaluation is the duplicate rows. "
        "11.70% of the table is an extra copy of another row. If we split first, one copy "
        "can go to train and another copy to test. The model is then scored on a flow it "
        "already saw, and the score looks better than it is. Monday has only benign traffic "
        "because that capture day had no attacks. The day is useful because it gives a large "
        "set of normal flows, so we can see how often a model raises a false alarm on "
        "ordinary traffic."
    )

    doc.add_heading("3. Method", 1)
    doc.add_heading("3.1 Cleaning and splits", 2)
    doc.add_paragraph(
        "We dropped seven identical copies of other columns: Subflow Fwd Packets, Subflow "
        "Bwd Packets, Avg Fwd Segment Size, Avg Bwd Segment Size, SYN Flag Count, CWE Flag "
        "Count and Fwd Header Length.1. We also dropped Destination Port. Some attacks in "
        "this lab always hit the same port, so a model can learn the port instead of the "
        "flow behaviour. Day and the original label stay out of the model input."
    )
    doc.add_paragraph(
        "We repaired the three web-attack labels. Infinity became NaN. Negative values in "
        "duration, rate, IAT, header length and min_seg_size_forward were clipped to 0. We "
        "kept those rows, because a clip keeps the rest of the flow. Window values of -1 "
        "were stored as two flag columns, win_fwd_missing and win_bwd_missing, and the -1 "
        "itself became NaN."
    )
    doc.add_paragraph(
        "Column removal came before deduplication. After Destination Port was gone, more "
        "rows became identical. The number of conflicting groups fell from 719 to 311, but "
        "those groups now covered 83,116 rows. We dropped every row in a conflicting group, "
        "because the same input cannot have two correct labels. Then we kept one copy of "
        "each remaining exact duplicate. The table went from 2,830,743 rows to 2,199,160 "
        "rows. PortScan fell from 158,930 rows to 1,851 rows, because many PortScan flows "
        "differed only by port."
    )
    doc.add_paragraph(
        "We split the cleaned rows 70/15/15 with seed 42, stratified by the original label. "
        "Train has 1,539,412 rows, validation 329,874 and test 329,874. Every split still "
        "contains all five days. We hashed each cleaned feature vector and found 0 shared "
        "hashes between train and validation, train and test, and validation and test. The "
        "split indices are saved in results/task2/split_indices.npz."
    )
    doc.add_paragraph(
        "The preprocessing pipeline was fitted on train only. It casts to float64, fills "
        "NaN with the training median, applies log1p, drops columns that are constant on "
        "train, and scales with StandardScaler. Validation and test were only transformed. "
        "After this step we had 64 features. The eight constant columns from the audit were "
        "removed here, because constant removal depends on the training values."
    )
    doc.add_paragraph(
        "A second hash check after the float32 transform found 162 validation rows, 161 "
        "test rows and 65 test-validation rows that now match another split. Distinct cleaned "
        "flows can collapse after rounding. Task 5 repeats the test score without those 161 "
        "rows. The scores barely move."
    )
    doc.add_paragraph(
        "Task 2 questions. Duplicates must be removed before splitting. If we split first, "
        "copies of the same flow can land on both sides. Column removal must come first for "
        "the same reason. If we drop Destination Port after deduplicating, rows that differed "
        "only by port stay in the table as separate rows. After the port is gone they become "
        "copies, and those copies can leak across the split. Steps that learn from the data "
        "are median imputation, constant-column removal and scaling. Label repair, clipping, "
        "flag columns, log1p, column drops that we chose from the audit, and the split itself "
        "do not learn from the labels or from validation and test. The difference matters "
        "because a learned step fitted on all rows would carry test information into training."
    )

    doc.add_heading("3.2 Classical baselines", 2)
    doc.add_paragraph(
        "Both baselines use the same 64 features and the same splits as the MLP. The training "
        "set has 1,539,412 rows, so we tuned on a stratified sample of 200,000 training rows "
        "and then refitted the chosen model on the full training set. We picked hyperparameters "
        "by validation PR-AUC. The test set was not used here."
    )
    doc.add_paragraph(
        "Logistic regression used class_weight='balanced' and solver lbfgs. We tried C = 0.01, "
        "0.1, 1.0 and 10.0. The best value was C = 10.0, with validation PR-AUC 0.9766. "
        "Histogram gradient boosting used early_stopping=False. We tried five settings of "
        "learning rate, max leaf nodes and max iterations. The best setting was learning rate "
        "0.1, 63 leaves and 100 iterations, with validation PR-AUC 0.9999 on the tuning run. "
        "After the full refit, validation PR-AUC was 0.9766 for logistic regression and 0.9989 "
        "for boosting. Full search tables are in Appendix A, Figures A9 and A10."
    )
    doc.add_paragraph("Table 3. Validation PR-AUC for every baseline setting we tried")
    add_table(
        doc,
        ["Model", "Setting", "Val PR-AUC"],
        [
            ["Logistic regression", "C = 0.01", "0.9693"],
            ["Logistic regression", "C = 0.1", "0.9741"],
            ["Logistic regression", "C = 1.0", "0.9763"],
            ["Logistic regression", "C = 10.0", "0.9766"],
            ["Hist. gradient boosting", "lr 0.05, 31 leaves, 100 iter", "0.9998"],
            ["Hist. gradient boosting", "lr 0.05, 63 leaves, 100 iter", "0.9999"],
            ["Hist. gradient boosting", "lr 0.10, 31 leaves, 100 iter", "0.9999"],
            ["Hist. gradient boosting", "lr 0.10, 63 leaves, 100 iter", "0.9999"],
            ["Hist. gradient boosting", "lr 0.10, 63 leaves, 200 iter", "0.9999"],
        ],
    )
    doc.add_paragraph(
        "Task 3 questions. Logistic regression tells us how far a linear model can go on "
        "these features. If the MLP only matches that score, the extra layers are not doing "
        "much. Boosting tells us how far a strong tabular model can go. If the MLP cannot "
        "beat boosting, the neural net is hard to justify on cost. Tree models often do well "
        "on flow tables because the features are already counts, rates and flags. A tree can "
        "split on a threshold such as packet count or duration without needing a smooth "
        "linear boundary."
    )

    doc.add_heading("3.3 MLP in PyTorch", 2)
    doc.add_paragraph(
        "We wrote the MLP and the training loop ourselves. The network is 64-128-64-1, with "
        "batch normalisation, ReLU and dropout 0.2 after each hidden layer. The last layer "
        "returns one logit. The model has 17,025 parameters. We trained with Adam, learning "
        "rate 0.001 and weight decay 1e-5, batch size 2,048, at most 30 epochs, and patience 5. "
        "Early stopping used validation PR-AUC and kept the best checkpoint. Training ran on "
        "Apple MPS."
    )
    doc.add_paragraph(
        "The cleaned training set is still imbalanced: 1,304,087 benign rows and 235,325 "
        "attack rows. We used BCEWithLogitsLoss with pos_weight = n_neg / n_pos = 5.5416. "
        "We also tried a second loss that gives rare attack families extra weight. Across "
        "seeds 42, 43 and 44, the plain binary loss had the higher mean validation PR-AUC, "
        "so we kept that loss. Seed 42 was fixed in advance for the final comparison."
    )
    doc.add_paragraph(
        "For the binary MLP, validation PR-AUC was 0.999802, 0.999772 and 0.999770. The mean "
        "is 0.999781 and the standard deviation is 0.000018. Training took 175.0 s, 195.6 s "
        "and 136.0 s. Seed 42 reached its best validation PR-AUC at epoch 30. Figure 2 shows "
        "the seed 42 curves. Loss falls quickly and then moves slowly. Validation PR-AUC "
        "stays above 0.999 after the first few epochs."
    )
    add_picture(doc, FIG2, 6.0)
    caption(doc, "Figure 2. Seed 42 training and validation loss, and validation PR-AUC, by epoch.")

    doc.add_paragraph("Table 4. Binary MLP results on the three seeds")
    add_table(
        doc,
        ["Seed", "Best epoch", "Val PR-AUC", "Train time (s)"],
        [
            ["42", "30", "0.999802", "175.0"],
            ["43", "30", "0.999772", "195.6"],
            ["44", "28", "0.999770", "136.0"],
            ["Mean", "-", "0.999781", "168.9"],
            ["Std", "-", "0.000018", "30.3"],
        ],
    )
    doc.add_paragraph(
        "Task 4 questions. pos_weight multiplies the loss on attack rows. A missed attack "
        "then costs more than a false alarm, which matters because attacks are the smaller "
        "class. We set it to the training ratio of benign rows to attack rows, 5.5416. Early "
        "stopping uses validation PR-AUC because the test set must stay unused until the "
        "final score. If we stopped on test PR-AUC, the test set would help choose the model. "
        "The seed spread on PR-AUC is only 0.000018. That is smaller than the gap between "
        "the MLP and boosting, and much smaller than the gap to logistic regression. A "
        "difference smaller than this seed noise would not be a real ranking."
    )

    doc.add_heading("4. Results", 1)
    doc.add_paragraph(
        "We chose one threshold per model on the validation set. The rule was the highest "
        "recall while keeping validation FPR at or below 0.1%. The frozen thresholds were "
        "0.98995 for logistic regression, 0.32540 for boosting and 0.80919 for the MLP. We "
        "then scored each model once on the test set. Table 5 is that comparison. PR-AUC is "
        "the primary metric."
    )
    doc.add_paragraph("Table 5. Test results with thresholds frozen from validation")
    add_table(
        doc,
        ["Model", "PR-AUC", "F1", "Precision", "Recall", "FPR", "ROC-AUC", "Train s", "ms/10k"],
        [
            ["MLP", "0.99978", "0.9943", "0.9946", "0.9939", "0.00097", "0.99996", "175.0", "151.2"],
            ["HGB", "0.99899", "0.9964", "0.9949", "0.9980", "0.00092", "0.99988", "46.1", "121.9"],
            ["LR", "0.97657", "0.8183", "0.9925", "0.6961", "0.00095", "0.99573", "24.4", "1.4"],
        ],
    )
    doc.add_paragraph(
        "The MLP has the highest test PR-AUC, 0.99978. Boosting is close at 0.99899 and has "
        "a slightly higher F1 and recall. Logistic regression keeps a similar FPR because of "
        "the same threshold rule, but recall falls to 0.696. Accuracy is 0.9982 for the MLP, "
        "0.9989 for boosting and 0.9527 for logistic regression. A model that always predicts "
        "BENIGN would already get 84.7% accuracy on this cleaned test set."
    )
    add_picture(doc, FIG3, 6.0)
    caption(doc, "Figure 3. MLP confusion matrix on the test set, and test precision-recall curves for the three models.")
    doc.add_paragraph(
        "The MLP confusion matrix is TN 279,177, FP 270, FN 308 and TP 50,119. Table 6 gives "
        "recall for each attack label. Heartbleed, SQL Injection and Infiltration have only "
        "2, 3 and 6 test rows, so we report counts and do not draw a conclusion from them."
    )
    doc.add_paragraph("Table 6. MLP recall on each attack label in the test set")
    add_table(
        doc,
        ["Label", "Caught / total", "Recall"],
        [
            ["Bot", "181 / 210", "86.19%"],
            ["DDoS", "19,196 / 19,202", "99.97%"],
            ["DoS GoldenEye", "1,531 / 1,542", "99.29%"],
            ["DoS Hulk", "25,737 / 25,903", "99.36%"],
            ["DoS Slowhttptest", "777 / 784", "99.11%"],
            ["DoS slowloris", "799 / 806", "99.13%"],
            ["FTP-Patator", "884 / 890", "99.33%"],
            ["Heartbleed", "2 / 2", "counts only"],
            ["Infiltration", "2 / 6", "counts only"],
            ["PortScan", "276 / 278", "99.28%"],
            ["SSH-Patator", "447 / 483", "92.55%"],
            ["Web Attack Brute Force", "196 / 220", "89.09%"],
            ["Web Attack SQL Injection", "0 / 3", "counts only"],
            ["Web Attack XSS", "91 / 98", "92.86%"],
        ],
    )
    doc.add_paragraph(
        "Most misses are DoS Hulk (166), SSH-Patator (36), Bot (29) and web brute force (24). "
        "We looked at ten errors, five false negatives and five false positives. The missed "
        "attacks are short. Their median duration is 232 microseconds, and 89.9% of false "
        "negatives have at most five packets. True attacks that the model caught have a median "
        "duration of about 63 seconds. Several missed DoS Hulk rows have two forward packets, "
        "no backward packets and no payload length. The false positives include very long "
        "Monday and Thursday benign flows with seven forward packets, no backward packets and "
        "a missing backward window. Those flows look thin, so the model treats them as attacks."
    )
    doc.add_paragraph(
        "If we drop the 161 test rows that match a training row after the float32 transform, "
        "MLP PR-AUC stays 0.99978 and the other metrics barely change. The ranking stays the same."
    )
    doc.add_paragraph(
        "On PR-AUC the MLP is the best model. Boosting trains in 46 s instead of 175 s, scores "
        "almost as high, and has a slightly better F1. For this tabular task the extra MLP cost "
        "is hard to justify if we only care about the operating point. Logistic regression is "
        "the cheapest model, but it misses too many attacks at the 0.1% FPR rule."
    )
    doc.add_paragraph(
        "Task 5 questions. PR-AUC is the primary metric because the classes are imbalanced and "
        "we care about catching attacks without flooding the SOC with false alarms. Accuracy "
        "can look high even when recall is weak. Logistic regression still has 95.3% accuracy "
        "while missing 15,325 test attacks. The MLP test FPR is 0.000966. If a SOC sees 1 million "
        "benign flows in a day, that FPR means about 966 false alarms. If the day has 1 million "
        "mixed flows with the same benign share as our test set, the MLP would raise about 818 "
        "false alarms. The vendor claim of 99.9% accuracy is not meaningful by itself. Our MLP "
        "already has 99.82% accuracy, and boosting has 99.89%. Those numbers hide the 308 missed "
        "attacks, the rare labels with almost no test rows, and the fact that a leaky split can "
        "push accuracy even higher."
    )

    doc.add_heading("5. Leakage experiment", 1)
    doc.add_paragraph(
        "We built a naive pipeline on purpose. It keeps duplicate rows, splits the raw "
        "2,830,743 rows at random with seed 42, and fits the scaler on all rows. The model is "
        "the same histogram gradient boosting setting as Task 3. The naive split has 1,981,520 "
        "train rows, 424,611 validation rows and 424,612 test rows."
    )
    doc.add_paragraph(
        "In that naive test set, 58,491 rows (13.78%) have an exact copy in training when we "
        "compare all 78 features and the label. 58,624 test rows match a training row on the "
        "78 features alone. After the same fixed feature rules as Task 2, 103,606 naive test "
        "rows match a training input. Figures A17 and A18 show the counts and the scaler fit "
        "on all 2,830,743 rows."
    )
    doc.add_paragraph("Table 7. Clean boosting versus the naive pipeline")
    add_table(
        doc,
        ["Pipeline", "PR-AUC", "F1", "Precision", "Recall", "FPR", "Accuracy"],
        [
            ["Clean", "0.99899", "0.99643", "0.99490", "0.99796", "0.00092", "0.99891"],
            ["Naive", "0.99905", "0.99672", "0.99568", "0.99776", "0.00106", "0.99871"],
        ],
    )
    doc.add_paragraph(
        "The naive numbers are close to the clean numbers. Precision moved the most, by 0.078 "
        "percentage points. Accuracy and recall even fell a little. The two test sets are "
        "different. The clean test attack share is 15.29%, and the naive test attack share is "
        "19.70%, because cleaning removed a large share of PortScan copies. On the naive test "
        "rows that had a copy in train, accuracy was 0.9986. On the other naive test rows it "
        "was 0.9987. The copies were not easier in this run. We still must not report the naive "
        "scores as the real result. The model was tested on rows it had already seen, and the "
        "scaler had already seen every row."
    )
    doc.add_paragraph(
        "Task 6 questions. Precision changed most between the naive and clean pipelines. Both "
        "setups already sit near the top of every metric, so the leftover gap is small. Precision "
        "moved more than PR-AUC because the naive test set still contains many repeated PortScan "
        "and DoS rows, and the scaler was fitted on the full table. A reviewer can look for this "
        "leak by asking whether duplicates were removed before the split, whether the scaler was "
        "fitted on train only, and whether any test hash also appears in train. If the paper never "
        "reports an overlap count, that is already a warning."
    )

    doc.add_heading("6. Discussion and limitations", 1)
    doc.add_paragraph(
        "The clean models look strong on this lab dataset. That does not mean they would work "
        "the same way on a real company network. CIC-IDS2017 was captured in a testbed. Some "
        "attacks always use the same port or the same short flow pattern. We dropped Destination "
        "Port, but other lab shortcuts can remain."
    )
    doc.add_paragraph(
        "Cleaning changed the problem. After we dropped the port, most PortScan rows collapsed "
        "into copies and were removed. The test set then has only 278 PortScan flows. A high "
        "PortScan recall on that small set is weaker evidence than the raw count of 158,930 rows "
        "suggests."
    )
    doc.add_paragraph(
        "Heartbleed, SQL Injection and Infiltration have too few test rows for a recall "
        "percentage. Engelen et al. also report labelling errors in this dataset [1]. We did not "
        "relabel flows by hand."
    )
    doc.add_paragraph(
        "The assignment asks us to use the test set once. Task 5 does that for the saved models. "
        "Earlier exploratory notebooks in this repository already scored some of these test rows. "
        "We used validation scores for tuning, but the test set was not fully untouched before "
        "the final run."
    )
    doc.add_paragraph(
        "The naive experiment did not show a huge score inflation. Both pipelines already score "
        "near 0.999. The leak is still real: 13.78% of naive test rows have a copy in train. A "
        "small metric gap does not make the naive setup valid."
    )
    doc.add_paragraph(
        "Timings come from one Apple Silicon machine with PyTorch on MPS. Another computer will "
        "give different seconds. Seed noise on MLP PR-AUC is tiny, so the ranking of the three "
        "models is stable on this split, but it is still one split of one dataset."
    )

    doc.add_heading("7. Conclusion", 1)
    doc.add_paragraph(
        "We audited CIC-IDS2017, cleaned it, and trained three detectors without sharing cleaned "
        "feature hashes across splits. The MLP reached test PR-AUC 0.99978 and missed 308 of "
        "50,427 attacks at a 0.097% FPR. Boosting was close and cheaper. Logistic regression "
        "missed many attacks at the same false-alarm rule. A 99.9% accuracy claim is easy to "
        "reach on this data. The useful checks are the audit, the zero-overlap split, PR-AUC, "
        "per-attack misses, and a leak test. On those checks the vendor number alone is not enough."
    )

    doc.add_heading("References", 1)
    doc.add_paragraph(
        '[1] G. Engelen, V. Rimmer, and W. Joosen, "Troubleshooting an intrusion detection '
        'dataset: the CICIDS2017 case study," in Proc. IEEE Security and Privacy Workshops, 2021.'
    )
    doc.add_paragraph(
        '[2] D. Arp et al., "Dos and don\'ts of machine learning in computer security," '
        "in Proc. USENIX Security, 2022."
    )
    doc.add_paragraph(
        '[3] I. Sharafaldin, A. H. Lashkari, and A. A. Ghorbani, "Toward generating a new '
        'intrusion detection dataset and intrusion traffic characterization," in Proc. ICISSP, 2018.'
    )
    doc.add_paragraph(
        '[4] Canadian Institute for Cybersecurity, "CIC-IDS2017 dataset," University of New '
        "Brunswick. [Online]. Available: https://www.unb.ca/cic/datasets/ids-2017.html"
    )

    doc.add_heading("Appendix A. Evidence", 1)
    doc.add_paragraph(
        "Each figure below is a notebook cell with the execution counter and the output. "
        "The numbers match the tables in the main text."
    )
    shots = [
        ("A1_task1_label_distribution.png", "Figure A1. Task 1: label distribution per day."),
        ("A2_task1_duplicates_conflicts.png", "Figure A2. Task 1: cell that counts duplicates and conflicting labels."),
        ("A3_task1_audit_table.png", "Figure A3. Task 1: final audit table."),
        ("A4_task2_dedup_counts.png", "Figure A4. Task 2: row counts before and after deduplication."),
        ("A8_task2_pipeline.png", "Figure A5. Task 2: preprocessing pipeline fitted on train and applied to validation and test."),
        ("A7_task2_overlap.png", "Figure A6. Task 2: overlap check showing 0 / 0 / 0."),
        ("A5_task2_split_sizes.png", "Figure A7. Task 2: split sizes."),
        ("A6_task2_label_counts.png", "Figure A8. Task 2: label counts per split."),
        ("A9_task3_lr_search.png", "Figure A9. Task 3: logistic regression search loop and validation PR-AUC for every C value."),
        ("A10_task3_hgb_search.png", "Figure A10. Task 3: boosting search loop and validation PR-AUC for every setting."),
        ("A11_task4_model_class.png", "Figure A11. Task 4: MLP class and parameter count."),
        ("A12_task4_training_loop.png", "Figure A12. Task 4: training loop with early stopping."),
        ("A14_task4_curves.png", "Figure A13. Task 4: learning curves."),
        ("A13_task4_seeds.png", "Figure A14. Task 4: three seeds with mean and standard deviation, plus training time."),
        ("A15_task5_test_metrics.png", "Figure A15. Task 5: test-set evaluation cell and metric table for all models."),
        ("A16_task5_confusion_recall.png", "Figure A16. Task 5: confusion matrix and recall per attack label with counts."),
        ("A17_task6_naive_split_overlap.png", "Figure A17. Task 6: naive pipeline split and count of test rows with a copy in train."),
        ("A18_task6_naive_scaler.png", "Figure A18. Task 6: naive scaler fitted on all rows."),
        ("A19_task6_naive_vs_clean.png", "Figure A19. Task 6: side-by-side metrics of the naive and clean pipelines."),
    ]
    for fname, cap in shots:
        add_picture(doc, BW / fname, 6.2)
        caption(doc, cap)

    doc.add_heading("Appendix B. Contributions and disclosure", 1)
    doc.add_paragraph(
        "Sansyzbaeva Aruzhan organised the Assignment 1 files, wrote the first Task 1 audit "
        "and saved the first report draft. Commits: ee1dcf3, a37191e, c003ef7."
    )
    doc.add_paragraph(
        "Balmukhamed Binur wrote the Task 1 and Task 2 notebooks, worked on Task 4, and "
        "updated the report files. Commits: 132513a, 81f9880, f9129b6, 02a59bf, 620c777."
    )
    doc.add_paragraph(
        "Yerkin Olzhas wrote Task 3, worked on Task 4, and wrote Task 5 and Task 6. "
        "Commits: d421415, 5661a0f, 68fdc9d."
    )
    doc.add_paragraph("Repository: https://github.com/binur-torrent/DeepLearning")
    doc.add_paragraph(
        "We used the course CIC-IDS2017 MachineLearningCSV files. We did not upload the raw "
        "data. We used pandas, NumPy, scikit-learn, PyTorch and matplotlib. We did not reuse "
        "a pretrained intrusion model."
    )
    doc.add_paragraph(
        "We used Grok in Cursor to help draft this report from the notebook outputs. We checked "
        "the numbers, tables and screenshots against the executed notebooks and the saved result "
        "files. Each of us still has to explain the work at the defence."
    )
    doc.add_paragraph(
        "Seeds: NumPy, scikit-learn and the split use 42. The MLP also uses 43 and 44. Hardware "
        "for the recorded run: Apple Silicon, macOS, Python 3.15.2, PyTorch on MPS."
    )

    force_black(doc)
    doc.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    build()
