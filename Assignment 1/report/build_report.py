#!/usr/bin/env python3
"""Build the Assignment 1 report as a Word file."""

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
SHOTS = ROOT / "screenshots"
FIG1 = ROOT.parent / "results" / "task1" / "label_distribution_per_day.png"
FIG2 = ROOT.parent / "results" / "task4" / "training_curves.png"
FIG3 = ROOT.parent / "results" / "task5" / "task5" / "evaluation.png"
OUT = ROOT / "DLC_A1_report.docx"


def set_run_font(run, name="Times New Roman", size=10, bold=False, italic=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)


def shade_cell(cell, color="D9E2F3"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def set_cell_border(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), "000000")
        tcBorders.append(el)
    tcPr.append(tcBorders)


def prevent_row_split(row):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    trPr.append(cant)


def set_two_columns(section):
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sectPr.append(cols)
    cols.set(qn("w:num"), "2")
    cols.set(qn("w:space"), "360")


def set_one_column(section):
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sectPr.append(cols)
    cols.set(qn("w:num"), "1")
    cols.set(qn("w:space"), "0")


def apply_page(section):
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)


def switch_columns(doc, num):
    section = doc.add_section(WD_SECTION.CONTINUOUS)
    apply_page(section)
    if num == 2:
        set_two_columns(section)
    else:
        set_one_column(section)
    add_page_number(section)
    return section


def full_width(doc):
    switch_columns(doc, 1)


def two_col(doc):
    switch_columns(doc, 2)


def add_page_number(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    set_run_font(run, size=9)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)


def para(doc, text, size=10, bold=False, italic=False, align="justify",
         space_before=0, space_after=6, first_line=True):
    p = doc.add_paragraph()
    p.alignment = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }[align]
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(min(space_after, 4) if space_after else 0)
    pf.line_spacing = 1.05
    if first_line and align == "justify":
        pf.first_line_indent = Cm(0.4)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic)
    return p


def mixed_para(doc, parts, size=10, align="justify", space_before=0,
               space_after=6, first_line=True):
    p = doc.add_paragraph()
    p.alignment = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
    }[align]
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(min(space_after, 4) if space_after else 0)
    pf.line_spacing = 1.05
    if first_line and align == "justify":
        pf.first_line_indent = Cm(0.4)
    for text, bold, italic in parts:
        run = p.add_run(text)
        set_run_font(run, size=size, bold=bold, italic=italic)
    return p


def heading(doc, text, size=11):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(8)
    pf.space_after = Pt(3)
    pf.first_line_indent = Cm(0)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=True)
    return p


def caption(doc, text, above=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(6 if above else 1)
    pf.space_after = Pt(1 if above else 6)
    pf.first_line_indent = Cm(0)
    run = p.add_run(text)
    set_run_font(run, size=9, italic=True)
    return p


def add_table(doc, headers, rows, col_widths=None, font=8):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(h)
        set_run_font(run, size=font, bold=True)
        shade_cell(cell)
        set_cell_border(cell)
    prevent_row_split(table.rows[0])
    for r_i, row in enumerate(rows):
        for c_i, val in enumerate(row):
            cell = table.rows[r_i + 1].cells[c_i]
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_i else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(str(val))
            set_run_font(run, size=font)
            set_cell_border(cell)
        prevent_row_split(table.rows[r_i + 1])
    usable = Inches(7.1)
    if col_widths is None:
        col_widths = [usable / len(headers)] * len(headers)
    for row in table.rows:
        for i, w in enumerate(col_widths):
            row.cells[i].width = w
    table.allow_autofit = False
    return table


def add_picture(doc, path, width_in=3.3, max_height_in=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run()
    if max_height_in is None:
        run.add_picture(str(path), width=Inches(width_in))
    else:
        from PIL import Image
        with Image.open(path) as im:
            w, h = im.size
        height_in = width_in * h / w
        if height_in > max_height_in:
            run.add_picture(str(path), height=Inches(max_height_in))
        else:
            run.add_picture(str(path), width=Inches(width_in))
    return p


def build():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    set_two_columns(section)
    add_page_number(section)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(10)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    # Title block stays readable in two columns.
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.space_after = Pt(6)
    r = t.add_run("Leakage-Free Data Preparation and MLP-Based Intrusion Detection")
    set_run_font(r, size=16, bold=True)

    a = doc.add_paragraph()
    a.alignment = WD_ALIGN_PARAGRAPH.CENTER
    a.paragraph_format.space_after = Pt(2)
    r = a.add_run("Balmukhamed Binur, Yerkin Olzhas, Sansyzbaeva Aruzhan")
    set_run_font(r, size=11)

    s = doc.add_paragraph()
    s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    s.paragraph_format.space_after = Pt(2)
    r = s.add_run("Team Asian Ninjas, CS-2427, Astana IT University")
    set_run_font(r, size=10, italic=True)

    e = doc.add_paragraph()
    e.alignment = WD_ALIGN_PARAGRAPH.CENTER
    e.paragraph_format.space_after = Pt(8)
    r = e.add_run("240876@astanait.edu.kz, 241620@astanait.edu.kz, 241134@astanait.edu.kz")
    set_run_font(r, size=9)

    mixed_para(
        doc,
        [("Abstract", True, True),
         ("—A vendor claimed 99.9% accuracy on CIC-IDS2017. We built our own detector on the same data and checked what a realistic score looks like. The raw files have 2,830,743 flows and 78 features. We found 331,200 duplicate rows, 7,144 rows with the same features but different labels, missing and infinite values, impossible negatives, repeated columns and broken web-attack labels. After cleaning we kept 2,199,160 flows and split them 70/15/15 with no shared feature hashes. On the test set the MLP reached PR-AUC 0.9998, histogram gradient boosting 0.9990 and logistic regression 0.9766. The MLP missed 308 attacks and raised 270 false alarms. A naive split left 58,491 test rows with a copy in training. Accuracy near 99.9% is easy on this data and does not prove the detector is ready for a real SOC.",
          False, False)],
        size=9,
        first_line=False,
        space_after=8,
    )

    heading(doc, "I. INTRODUCTION")
    para(doc, "We were asked to act as junior ML engineers in a company SOC. A vendor offered a neural intrusion detector and claimed 99.9% accuracy on the public CIC-IDS2017 dataset. Before anyone pays for that system, we needed our own model and an honest look at the data.")
    para(doc, "On this dataset almost any model can reach 99% accuracy. Many published scores are too high because test flows, or exact copies of them, leaked into training. The assignment lists the usual problems: duplicate rows, conflicting labels, NaN and Infinity, repeated columns, Destination Port as a shortcut, and labelling errors reported by Engelen, Rimmer and Joosen [1]. Arp et al. also warn that security papers often leak information between train and test [2].")
    para(doc, "Our task is binary. BENIGN is 0 and every attack label is 1. We keep the original attack name so we can see which attacks the model misses. We trained an MLP in PyTorch and compared it with logistic regression and histogram gradient boosting. The main score is PR-AUC. We also ran a naive pipeline to see how a leaky setup changes the numbers.")

    heading(doc, "II. DATA")
    para(doc, "We used the eight MachineLearningCSV files from CIC-IDS2017. Each file is one capture session. We stripped spaces from column names, read the numeric columns as float32 and added a day column. The combined table has 2,830,743 rows and 78 features. Memory use was about 0.89 GB. Fig. 1 and Table I show how the labels sit across the week.")
    full_width(doc)
    add_picture(doc, FIG1, 5.6)
    caption(doc, "Fig. 1. Benign and attack flows in each capture file. The x-axis is the number of flows.")

    caption(doc, "TABLE I. LABEL COUNTS IN THE RAW DATA", above=True)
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
        font=8,
    )
    two_col(doc)
    para(doc, "Attacks are 19.7% of the raw rows. Monday has 529,918 flows and no attacks. Wednesday has 36.48% attacks, mostly DoS. Friday afternoon is more than half attack traffic because of PortScan and DDoS. Heartbleed, SQL Injection and Infiltration are rare, so we later report them as counts only.", first_line=True, space_before=6)

    full_width(doc)
    caption(doc, "TABLE II. AUDIT FINDINGS", above=True)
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
        font=8,
    )
    two_col(doc)
    para(doc, "The duplicate count ignores the day column and keeps the label. Most extra copies are BENIGN, PortScan and DoS Hulk. The 719 conflicting groups are mostly BENIGN mixed with PortScan or DoS Hulk. NaN and Infinity sit only in Flow Bytes/s and Flow Packets/s. The -1 values in the TCP window columns are missing-value codes, not real window sizes. The three web-attack labels contain a broken character, so we repaired them before any split. Screenshots of the audit are in Appendix A, Fig. A1 to Fig. A3.", space_before=6)

    mixed_para(doc, [("Task 1 questions. ", True, False),
                     ("The most dangerous problem for evaluation is the duplicate rows. 11.70% of the table is an extra copy of another row. If we split first, one copy can go to train and another copy to test. The model is then scored on a flow it already saw, and the score looks better than it is. Monday has only benign traffic because that capture day had no attacks. The day is useful because it gives a large set of normal flows, so we can see how often a model raises a false alarm on ordinary traffic.", False, False)])

    heading(doc, "III. METHOD")
    heading(doc, "A. Cleaning and splits", size=10)
    para(doc, "We dropped seven identical copies of other columns: Subflow Fwd Packets, Subflow Bwd Packets, Avg Fwd Segment Size, Avg Bwd Segment Size, SYN Flag Count, CWE Flag Count and Fwd Header Length.1. We also dropped Destination Port. Some attacks in this lab always hit the same port, so a model can learn the port instead of the flow behaviour. Day and the original label stay out of the model input.")
    para(doc, "We repaired the three web-attack labels. Infinity became NaN. Negative values in duration, rate, IAT, header length and min_seg_size_forward were clipped to 0. We did not delete those rows, because a clip keeps the rest of the flow. Window values of -1 were stored as two flag columns, win_fwd_missing and win_bwd_missing, and the -1 itself became NaN.")
    para(doc, "Column removal came before deduplication. After Destination Port was gone, more rows became identical. The number of conflicting groups fell from 719 to 311, but those groups now covered 83,116 rows. We dropped every row in a conflicting group, because the same input cannot have two correct labels. Then we kept one copy of each remaining exact duplicate. The table went from 2,830,743 rows to 2,199,160 rows. PortScan fell from 158,930 rows to 1,851 rows, because many PortScan flows differed only by port.")
    para(doc, "We split the cleaned rows 70/15/15 with seed 42, stratified by the original label. Train has 1,539,412 rows, validation 329,874 and test 329,874. Every split still contains all five days. We hashed each cleaned feature vector and found 0 shared hashes between train and validation, train and test, and validation and test. The split indices are saved in results/task2/split_indices.npz.")
    para(doc, "The preprocessing pipeline was fitted on train only. It casts to float64, fills NaN with the training median, applies log1p, drops columns that are constant on train, and scales with StandardScaler. Validation and test were only transformed. After this step we had 64 features. The eight constant columns from the audit were removed here, because constant removal depends on the training values.")
    para(doc, "A second hash check after the float32 transform found 162 validation rows, 161 test rows and 65 test-validation rows that now match another split. Distinct cleaned flows can collapse after rounding. Task 5 repeats the test score without those 161 rows. The scores barely move.")

    mixed_para(doc, [("Task 2 questions. ", True, False),
                     ("Duplicates must be removed before splitting. If we split first, copies of the same flow can land on both sides. Column removal must come first for the same reason. If we drop Destination Port after deduplicating, rows that differed only by port stay in the table as separate rows. After the port is gone they become copies, and those copies can leak across the split. Steps that learn from the data are median imputation, constant-column removal and scaling. Label repair, clipping, flag columns, log1p, column drops that we chose from the audit, and the split itself do not learn from the labels or from validation and test. The difference matters because a learned step fitted on all rows would carry test information into training.", False, False)])

    heading(doc, "B. Classical baselines", size=10)
    para(doc, "Both baselines use the same 64 features and the same splits as the MLP. The training set has 1,539,412 rows, so we tuned on a stratified sample of 200,000 training rows and then refitted the chosen model on the full training set. We picked hyperparameters by validation PR-AUC. The test set was not used here.")
    para(doc, "Logistic regression used class_weight='balanced' and solver lbfgs. We tried C = 0.01, 0.1, 1.0 and 10.0. The best value was C = 10.0, with validation PR-AUC 0.9766. Histogram gradient boosting used early_stopping=False. We tried five settings of learning rate, max leaf nodes and max iterations. The best setting was learning rate 0.1, 63 leaves and 100 iterations, with validation PR-AUC 0.9999 on the tuning run. After the full refit, validation PR-AUC was 0.9766 for logistic regression and 0.9989 for boosting. Full search tables are in Appendix A, Fig. A9 and Fig. A10.")

    full_width(doc)
    caption(doc, "TABLE III. VALIDATION PR-AUC FOR EVERY BASELINE SETTING WE TRIED", above=True)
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
        font=8,
    )
    two_col(doc)

    mixed_para(doc, [("Task 3 questions. ", True, False),
                     ("Logistic regression tells us how far a linear model can go on these features. If the MLP only matches that score, the extra layers are not doing much. Boosting tells us how far a strong tabular model can go. If the MLP cannot beat boosting, the neural net is hard to justify on cost. Tree models often do well on flow tables because the features are already counts, rates and flags. A tree can split on a threshold such as packet count or duration without needing a smooth linear boundary.", False, False)],
               space_before=6)

    heading(doc, "C. MLP in PyTorch", size=10)
    para(doc, "We wrote the MLP and the training loop ourselves. The network is 64-128-64-1, with batch normalisation, ReLU and dropout 0.2 after each hidden layer. The last layer returns one logit. The model has 17,025 parameters. We trained with Adam, learning rate 0.001 and weight decay 1e-5, batch size 2,048, at most 30 epochs, and patience 5. Early stopping used validation PR-AUC and kept the best checkpoint. Training ran on Apple MPS.")
    para(doc, "The cleaned training set is still imbalanced: 1,304,087 benign rows and 235,325 attack rows. We used BCEWithLogitsLoss with pos_weight = n_neg / n_pos = 5.5416. We also tried a second loss that gives rare attack families extra weight. Across seeds 42, 43 and 44, the plain binary loss had the higher mean validation PR-AUC, so we kept that loss. Seed 42 was fixed in advance for the final comparison.")
    para(doc, "For the binary MLP, validation PR-AUC was 0.999802, 0.999772 and 0.999770. The mean is 0.999781 and the standard deviation is 0.000018. Training took 175.0 s, 195.6 s and 136.0 s. Seed 42 reached its best validation PR-AUC at epoch 30. Fig. 2 shows the seed 42 curves. Loss falls quickly and then moves slowly. Validation PR-AUC stays above 0.999 after the first few epochs.")
    full_width(doc)
    add_picture(doc, FIG2, 5.8)
    caption(doc, "Fig. 2. Seed 42 training and validation loss, and validation PR-AUC, by epoch. Loss has no extra unit beyond the weighted BCE value.")

    caption(doc, "TABLE IV. BINARY MLP RESULTS ON THE THREE SEEDS", above=True)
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
        font=8,
    )
    two_col(doc)

    mixed_para(doc, [("Task 4 questions. ", True, False),
                     ("pos_weight multiplies the loss on attack rows. A missed attack then costs more than a false alarm, which matters because attacks are the smaller class. We set it to the training ratio of benign rows to attack rows, 5.5416. Early stopping uses validation PR-AUC because the test set must stay unused until the final score. If we stopped on test PR-AUC, the test set would help choose the model. The seed spread on PR-AUC is only 0.000018. That is smaller than the gap between the MLP and boosting, and much smaller than the gap to logistic regression. A difference smaller than this seed noise would not be a real ranking.", False, False)],
               space_before=6)

    heading(doc, "IV. RESULTS")
    para(doc, "We chose one threshold per model on the validation set. The rule was the highest recall while keeping validation FPR at or below 0.1%. The frozen thresholds were 0.98995 for logistic regression, 0.32540 for boosting and 0.80919 for the MLP. We then scored each model once on the test set. Table V is that comparison. PR-AUC is the primary metric.")

    full_width(doc)
    caption(doc, "TABLE V. TEST RESULTS WITH THRESHOLDS FROZEN FROM VALIDATION", above=True)
    add_table(
        doc,
        ["Model", "PR-AUC", "F1", "Prec.", "Rec.", "FPR", "ROC-AUC", "Train s", "ms/10k"],
        [
            ["MLP", "0.99978", "0.9943", "0.9946", "0.9939", "0.00097", "0.99996", "175.0", "151.2"],
            ["HGB", "0.99899", "0.9964", "0.9949", "0.9980", "0.00092", "0.99988", "46.1", "121.9"],
            ["LR", "0.97657", "0.8183", "0.9925", "0.6961", "0.00095", "0.99573", "24.4", "1.4"],
        ],
        font=8,
    )
    two_col(doc)
    para(doc, "The MLP has the highest test PR-AUC, 0.99978. Boosting is close at 0.99899 and has a slightly higher F1 and recall. Logistic regression keeps a similar FPR because of the same threshold rule, but recall falls to 0.696. Accuracy is 0.9982 for the MLP, 0.9989 for boosting and 0.9527 for logistic regression. A model that always predicts BENIGN would already get 84.7% accuracy on this cleaned test set.", space_before=6)
    full_width(doc)
    add_picture(doc, FIG3, 5.8)
    caption(doc, "Fig. 3. MLP confusion matrix on the test set, and test precision-recall curves for the three models. Axes are counts, recall and precision.")
    two_col(doc)

    para(doc, "The MLP confusion matrix is TN 279,177, FP 270, FN 308 and TP 50,119. Table VI gives recall for each attack label. Heartbleed, SQL Injection and Infiltration have only 2, 3 and 6 test rows, so we report counts and do not draw a conclusion from them.")

    full_width(doc)
    caption(doc, "TABLE VI. MLP RECALL ON EACH ATTACK LABEL IN THE TEST SET", above=True)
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
        font=8,
    )
    two_col(doc)
    para(doc, "Most misses are DoS Hulk (166), SSH-Patator (36), Bot (29) and web brute force (24). We looked at ten errors, five false negatives and five false positives. The missed attacks are short. Their median duration is 232 microseconds, and 89.9% of false negatives have at most five packets. True attacks that the model caught have a median duration of about 63 seconds. Several missed DoS Hulk rows have two forward packets, no backward packets and no payload length. The false positives include very long Monday and Thursday benign flows with seven forward packets, no backward packets and a missing backward window. Those flows look thin, so the model treats them as attacks.", space_before=6)
    para(doc, "If we drop the 161 test rows that match a training row after the float32 transform, MLP PR-AUC stays 0.99978 and the other metrics barely change. The ranking stays the same.")
    para(doc, "On PR-AUC the MLP is the best model. It is not clearly worth the extra cost. Boosting trains in 46 s instead of 175 s, scores almost as high, and has a slightly better F1. Logistic regression is the cheapest model, but it misses too many attacks at the 0.1% FPR rule.")

    mixed_para(doc, [("Task 5 questions. ", True, False),
                     ("PR-AUC is the primary metric because the classes are imbalanced and we care about catching attacks without flooding the SOC with false alarms. Accuracy can look high even when recall is weak. Logistic regression still has 95.3% accuracy while missing 15,325 test attacks. The MLP test FPR is 0.000966. If a SOC sees 1 million benign flows in a day, that FPR means about 966 false alarms. If the day has 1 million mixed flows with the same benign share as our test set, the MLP would raise about 818 false alarms. The vendor claim of 99.9% accuracy is not meaningful by itself. Our MLP already has 99.82% accuracy, and boosting has 99.89%. Those numbers hide the 308 missed attacks, the rare labels with almost no test rows, and the fact that a leaky split can push accuracy even higher.", False, False)])

    heading(doc, "V. LEAKAGE EXPERIMENT")
    para(doc, "We built a naive pipeline on purpose. It keeps duplicate rows, splits the raw 2,830,743 rows at random with seed 42, and fits the scaler on all rows. The model is the same histogram gradient boosting setting as Task 3. The naive split has 1,981,520 train rows, 424,611 validation rows and 424,612 test rows.")
    para(doc, "In that naive test set, 58,491 rows (13.78%) have an exact copy in training when we compare all 78 features and the label. 58,624 test rows match a training row on the 78 features alone. After the same fixed feature rules as Task 2, 103,606 naive test rows match a training input. Fig. A17 and Fig. A18 show the counts and the scaler fit on all 2,830,743 rows.")

    full_width(doc)
    caption(doc, "TABLE VII. CLEAN BOOSTING VERSUS THE NAIVE PIPELINE", above=True)
    add_table(
        doc,
        ["Pipeline", "PR-AUC", "F1", "Prec.", "Rec.", "FPR", "Acc."],
        [
            ["Clean", "0.99899", "0.99643", "0.99490", "0.99796", "0.00092", "0.99891"],
            ["Naive", "0.99905", "0.99672", "0.99568", "0.99776", "0.00106", "0.99871"],
        ],
        font=8,
    )
    two_col(doc)
    para(doc, "The naive numbers are not a large jump. Precision moved the most, by 0.078 percentage points. Accuracy and recall even fell a little. The two test sets are not the same. The clean test attack share is 15.29%, and the naive test attack share is 19.70%, because cleaning removed a large share of PortScan copies. On the naive test rows that had a copy in train, accuracy was 0.9986. On the other naive test rows it was 0.9987. The copies were not easier in this run. We still must not report the naive scores as the real result. The model was tested on rows it had already seen, and the scaler had already seen every row.", space_before=6)

    mixed_para(doc, [("Task 6 questions. ", True, False),
                     ("Precision changed most between the naive and clean pipelines. Both setups already sit near the top of every metric, so the leftover gap is small. Precision moved more than PR-AUC because the naive test set still contains many repeated PortScan and DoS rows, and the scaler was fitted on the full table. A reviewer can look for this leak by asking whether duplicates were removed before the split, whether the scaler was fitted on train only, and whether any test hash also appears in train. If the paper never reports an overlap count, that is already a warning.", False, False)])

    heading(doc, "VI. DISCUSSION AND LIMITATIONS")
    para(doc, "The clean models look strong on this lab dataset. That does not mean they would work the same way on a real company network. CIC-IDS2017 was captured in a testbed. Some attacks always use the same port or the same short flow pattern. We dropped Destination Port, but other lab shortcuts can remain.")
    para(doc, "Cleaning changed the problem. After we dropped the port, most PortScan rows collapsed into copies and were removed. The test set then has only 278 PortScan flows. A high PortScan recall on that small set is weaker evidence than the raw count of 158,930 rows suggests.")
    para(doc, "Heartbleed, SQL Injection and Infiltration have too few test rows for a recall percentage. Engelen et al. also report labelling errors in this dataset [1]. We did not relabel flows by hand.")
    para(doc, "The assignment asks us to use the test set once. Task 5 does that for the saved models. Earlier exploratory notebooks in this repository already scored some of these test rows. We used validation scores for tuning, but the test set was not fully untouched before the final run.")
    para(doc, "The naive experiment did not show a huge score inflation. Both pipelines already score near 0.999. The leak is still real: 13.78% of naive test rows have a copy in train. A small metric gap does not make the naive setup valid.")
    para(doc, "Timings come from one Apple Silicon machine with PyTorch on MPS. Another computer will give different seconds. Seed noise on MLP PR-AUC is tiny, so the ranking of the three models is stable on this split, but it is still one split of one dataset.")

    heading(doc, "VII. CONCLUSION")
    para(doc, "We audited CIC-IDS2017, cleaned it, and trained three detectors without sharing cleaned feature hashes across splits. The MLP reached test PR-AUC 0.99978 and missed 308 of 50,427 attacks at a 0.097% FPR. Boosting was close and cheaper. Logistic regression missed many attacks at the same false-alarm rule. A 99.9% accuracy claim is easy to reach on this data. The useful checks are the audit, the zero-overlap split, PR-AUC, per-attack misses, and a leak test. On those checks the vendor number alone is not enough.")

    heading(doc, "REFERENCES")
    para(doc, "[1] G. Engelen, V. Rimmer, and W. Joosen, \"Troubleshooting an intrusion detection dataset: the CICIDS2017 case study,\" in Proc. IEEE Security and Privacy Workshops, 2021.", first_line=False, align="left")
    para(doc, "[2] D. Arp et al., \"Dos and don'ts of machine learning in computer security,\" in Proc. USENIX Security, 2022.", first_line=False, align="left")
    para(doc, "[3] I. Sharafaldin, A. H. Lashkari, and A. A. Ghorbani, \"Toward generating a new intrusion detection dataset and intrusion traffic characterization,\" in Proc. ICISSP, 2018.", first_line=False, align="left")
    para(doc, "[4] Canadian Institute for Cybersecurity, \"CIC-IDS2017 dataset,\" University of New Brunswick. [Online]. Available: https://www.unb.ca/cic/datasets/ids-2017.html", first_line=False, align="left")

    # Appendix on one column so screenshots stay readable.
    new_section = doc.add_section()
    new_section.page_width = Inches(8.5)
    new_section.page_height = Inches(11)
    new_section.left_margin = Inches(0.7)
    new_section.right_margin = Inches(0.7)
    new_section.top_margin = Inches(0.7)
    new_section.bottom_margin = Inches(0.7)
    set_one_column(new_section)
    add_page_number(new_section)

    heading(doc, "APPENDIX A. EVIDENCE")
    para(doc, "Each figure below is a notebook cell with the execution counter and the output. The numbers match the tables in the main text.", first_line=False)

    shots = [
        ("A1_task1_label_distribution.png", "Fig. A1. Task 1: label distribution per day."),
        ("A2_task1_duplicates_conflicts.png", "Fig. A2. Task 1: cell that counts duplicates and conflicting labels."),
        ("A3_task1_audit_table.png", "Fig. A3. Task 1: final audit table."),
        ("A4_task2_dedup_counts.png", "Fig. A4. Task 2: row counts before and after deduplication."),
        ("A8_task2_pipeline.png", "Fig. A5. Task 2: preprocessing pipeline fitted on train and applied to validation and test."),
        ("A7_task2_overlap.png", "Fig. A6. Task 2: overlap check showing 0 / 0 / 0."),
        ("A5_task2_split_sizes.png", "Fig. A7. Task 2: split sizes."),
        ("A6_task2_label_counts.png", "Fig. A8. Task 2: label counts per split."),
        ("A9_task3_lr_search.png", "Fig. A9. Task 3: logistic regression search loop and validation PR-AUC for every C value."),
        ("A10_task3_hgb_search.png", "Fig. A10. Task 3: boosting search loop and validation PR-AUC for every setting."),
        ("A11_task4_model_class.png", "Fig. A11. Task 4: MLP class and parameter count."),
        ("A12_task4_training_loop.png", "Fig. A12. Task 4: training loop with early stopping."),
        ("A14_task4_curves.png", "Fig. A13. Task 4: learning curves."),
        ("A13_task4_seeds.png", "Fig. A14. Task 4: three seeds with mean and standard deviation, plus training time."),
        ("A15_task5_test_metrics.png", "Fig. A15. Task 5: test-set evaluation cell and metric table for all models."),
        ("A16_task5_confusion_recall.png", "Fig. A16. Task 5: confusion matrix and recall per attack label with counts."),
        ("A17_task6_naive_split_overlap.png", "Fig. A17. Task 6: naive pipeline split and count of test rows with a copy in train."),
        ("A18_task6_naive_scaler.png", "Fig. A18. Task 6: naive scaler fitted on all rows."),
        ("A19_task6_naive_vs_clean.png", "Fig. A19. Task 6: side-by-side metrics of the naive and clean pipelines."),
    ]
    for fname, cap in shots:
        add_picture(doc, SHOTS / fname, 7.0, max_height_in=8.6)
        caption(doc, cap)

    heading(doc, "APPENDIX B. CONTRIBUTIONS AND DISCLOSURE")
    para(doc, "Sansyzbaeva Aruzhan organised the Assignment 1 files, wrote the first Task 1 audit and saved the first report draft. Commits: ee1dcf3, a37191e, c003ef7.", first_line=False)
    para(doc, "Balmukhamed Binur wrote the Task 1 and Task 2 notebooks, worked on Task 4, and updated the report files. Commits: 132513a, 81f9880, f9129b6, 02a59bf, 620c777.", first_line=False)
    para(doc, "Yerkin Olzhas wrote Task 3, worked on Task 4, and wrote Task 5 and Task 6. Commits: d421415, 5661a0f, 68fdc9d.", first_line=False)
    para(doc, "Repository: https://github.com/binur-torrent/DeepLearning", first_line=False)
    para(doc, "We used the course CIC-IDS2017 MachineLearningCSV files. We did not upload the raw data. We used pandas, NumPy, scikit-learn, PyTorch and matplotlib. We did not reuse a pretrained intrusion model.", first_line=False)
    para(doc, "We used Grok in Cursor to help draft this report from the notebook outputs. We checked the numbers, tables and screenshots against the executed notebooks and the saved result files. Each of us still has to explain the work at the defence.", first_line=False)
    para(doc, "Seeds: NumPy, scikit-learn and the split use 42. The MLP also uses 43 and 44. Hardware for the recorded run: Apple Silicon, macOS, Python 3.15.2, PyTorch on MPS.", first_line=False)

    doc.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    build()
