#!/usr/bin/env python3
"""Short black-and-white Assignment 1 report. Screenshots come from the existing Word file."""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
IMG = ROOT / "from_docx"
OUT = ROOT / "DLC_A1_report.docx"

# Images extracted from the previous Word report, in document order.
FIG1 = IMG / "img01.png"
FIG2 = IMG / "img02.png"
FIG3 = IMG / "img03.png"
SHOTS = [
    (IMG / "img04.png", "Figure A1. Task 1: label distribution per day."),
    (IMG / "img05.png", "Figure A2. Task 1: cell that counts duplicates and conflicting labels."),
    (IMG / "img06.png", "Figure A3. Task 1: final audit table."),
    (IMG / "img07.png", "Figure A4. Task 2: row counts before and after deduplication."),
    (IMG / "img08.png", "Figure A5. Task 2: preprocessing pipeline fitted on train and applied to validation and test."),
    (IMG / "img09.png", "Figure A6. Task 2: overlap check showing 0 / 0 / 0."),
    (IMG / "img10.png", "Figure A7. Task 2: split sizes."),
    (IMG / "img11.png", "Figure A8. Task 2: label counts per split."),
    (IMG / "img12.png", "Figure A9. Task 3: logistic regression search loop and validation PR-AUC for every C value."),
    (IMG / "img13.png", "Figure A10. Task 3: boosting search loop and validation PR-AUC for every setting."),
    (IMG / "img14.png", "Figure A11. Task 4: MLP class and parameter count."),
    (IMG / "img15.png", "Figure A12. Task 4: training loop with early stopping."),
    (IMG / "img16.png", "Figure A13. Task 4: learning curves."),
    (IMG / "img17.png", "Figure A14. Task 4: three seeds with mean and standard deviation, plus training time."),
    (IMG / "img18.png", "Figure A15. Task 5: test-set evaluation cell and metric table for all models."),
    (IMG / "img19.png", "Figure A16. Task 5: confusion matrix and recall per attack label with counts."),
    (IMG / "img20.png", "Figure A17. Task 6: naive pipeline split and count of test rows with a copy in train."),
    (IMG / "img21.png", "Figure A18. Task 6: naive scaler fitted on all rows."),
    (IMG / "img22.png", "Figure A19. Task 6: side-by-side metrics of the naive and clean pipelines."),
]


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


def add_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for i, header in enumerate(headers):
        table.rows[0].cells[i].text = header
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row):
            table.rows[r].cells[c].text = str(value)
    for i, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
        if i == 0:
            hdr = OxmlElement("w:tblHeader")
            trPr.append(hdr)
        for cell in row.cells:
            for para in cell.paragraphs:
                para.paragraph_format.space_after = Pt(0)
                para.paragraph_format.space_before = Pt(0)
                for run in para.runs:
                    run.font.size = Pt(8.5)
    doc.add_paragraph()
    return table


def add_picture(doc, path, width=5.6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width))


def caption(doc, text):
    p = doc.add_paragraph(text)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(8)
    for run in p.runs:
        run.italic = True
        run.font.size = Pt(10)


def build():
    missing = [p for p in [FIG1, FIG2, FIG3] + [s[0] for s in SHOTS] if not p.exists()]
    if missing:
        raise FileNotFoundError(missing)

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)
    normal = doc.styles["Normal"]
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = 1.05
    for style_name, before, after in [
        ("Heading 1", 8, 3),
        ("Heading 2", 6, 2),
        ("Title", 0, 4),
    ]:
        st = doc.styles[style_name]
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
    force_black(doc)

    doc.add_heading("Leakage-Free Data Preparation and MLP-Based Intrusion Detection", 0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("Balmukhamed Binur, Yerkin Olzhas, Sansyzbaeva Aruzhan\n")
    p.add_run("Team Asian Ninjas, CS-2427, Astana IT University\n")
    p.add_run("240876, 241620, 241134")

    doc.add_heading("Abstract", 1)
    doc.add_paragraph(
        "A vendor claimed 99.9% accuracy on CIC-IDS2017. We built our own detector on the "
        "same data and checked what a realistic score looks like. The raw files have "
        "2,830,743 flows and 78 features. We found 331,200 duplicate rows, 7,144 rows with "
        "the same features but different labels, missing values, impossible negatives and "
        "broken web-attack labels. After cleaning we kept 2,199,160 flows and split them "
        "70/15/15 with no shared feature hashes. On the test set the MLP reached PR-AUC "
        "0.9998, histogram gradient boosting 0.9990 and logistic regression 0.9766. The MLP "
        "missed 308 attacks and raised 270 false alarms. A naive split left 58,491 test rows "
        "with a copy in training. Accuracy near 99.9% is easy on this data and does not prove "
        "the detector is ready for a real SOC."
    )

    doc.add_heading("1. Introduction", 1)
    doc.add_paragraph(
        "We were asked to act as junior ML engineers in a company SOC. A vendor offered a "
        "neural intrusion detector and claimed 99.9% accuracy on CIC-IDS2017. Before anyone "
        "pays for that system, we needed our own model and a careful look at the data."
    )
    doc.add_paragraph(
        "On this dataset almost any model can reach 99% accuracy. Many published scores are "
        "too high because test flows, or exact copies of them, leaked into training [1], [2]. "
        "Our task is binary. BENIGN is 0 and every attack label is 1. We keep the original "
        "attack name so we can see which attacks the model misses. We trained an MLP in "
        "PyTorch and compared it with logistic regression and histogram gradient boosting. "
        "The main score is PR-AUC."
    )

    doc.add_heading("2. Data", 1)
    doc.add_paragraph(
        "We used the eight MachineLearningCSV files from CIC-IDS2017. Each file is one "
        "capture session. We stripped spaces from column names, read the numeric columns as "
        "float32 and added a day column. The combined table has 2,830,743 rows and 78 "
        "features. Attacks are 19.7% of the raw rows. Monday has 529,918 flows and no "
        "attacks. Figure A1 shows the label counts per day. Table 1 is the audit."
    )

    doc.add_paragraph("Table 1. Audit findings")
    add_table(
        doc,
        ["Finding", "Result", "What we do next"],
        [
            ["Exact duplicates", "331,200 rows (11.70%)", "Remove before split"],
            ["Conflicting duplicates", "719 groups, 7,144 rows", "Drop the group"],
            ["NaN / Infinity", "1,358 NaN, 4,376 Inf", "Impute on train only"],
            ["Impossible negatives", "3,580 values, 2,926 rows", "Clip to 0"],
            ["Missing TCP windows", "2,442,741 values of -1", "Flag and impute"],
            ["Constant / identical columns", "8 constant, 7 pairs", "Drop on train / drop copies"],
            ["Broken labels", "3 labels, 2,180 rows", "Repair the strings"],
        ],
    )
    doc.add_paragraph(
        "The duplicate count ignores the day column and keeps the label. NaN and Infinity sit "
        "only in Flow Bytes/s and Flow Packets/s. The -1 values in the TCP window columns are "
        "missing-value codes. Heartbleed, SQL Injection and Infiltration are rare, so we later "
        "report them as counts only. Screenshots of the audit are in Appendix A, Figures A1 to A3."
    )
    doc.add_paragraph(
        "The most dangerous problem for evaluation is the duplicate rows. 11.70% of the table "
        "is an extra copy of another row. If we split first, one copy can go to train and "
        "another copy to test. The model is then scored on a flow it already saw. Monday has "
        "only benign traffic because that capture day had no attacks. The day is useful because "
        "it gives a large set of normal flows, so we can see how often a model raises a false "
        "alarm on ordinary traffic."
    )

    doc.add_heading("3. Method", 1)
    doc.add_heading("3.1 Cleaning and splits", 2)
    doc.add_paragraph(
        "We dropped seven identical copies of other columns and Destination Port. Some attacks "
        "in this lab always hit the same port, so a model can learn the port instead of the "
        "flow behaviour. We repaired the three web-attack labels. Infinity became NaN. Negative "
        "values in duration, rate, IAT, header length and min_seg_size_forward were clipped to "
        "0. Window values of -1 were stored as two flag columns, and the -1 itself became NaN."
    )
    doc.add_paragraph(
        "Column removal came before deduplication. After Destination Port was gone, more rows "
        "became identical. Conflicting groups fell from 719 to 311, but those groups now covered "
        "83,116 rows. We dropped every row in a conflicting group, then kept one copy of each "
        "remaining exact duplicate. The table went from 2,830,743 rows to 2,199,160 rows. "
        "PortScan fell from 158,930 rows to 1,851 rows, because many PortScan flows differed "
        "only by port."
    )
    doc.add_paragraph(
        "We split the cleaned rows 70/15/15 with seed 42, stratified by the original label. "
        "Train has 1,539,412 rows, validation 329,874 and test 329,874. We hashed each cleaned "
        "feature vector and found 0 shared hashes between the splits. The pipeline was fitted "
        "on train only: median imputation, log1p, constant-column removal and StandardScaler. "
        "After this step we had 64 features. A second hash check after the float32 transform "
        "found 161 test rows that now match a training row. Task 5 repeats the test score "
        "without those rows. The scores barely move."
    )
    doc.add_paragraph(
        "Duplicates must be removed before splitting. If we split first, copies of the same "
        "flow can land on both sides. Column removal must come first for the same reason. If "
        "we drop Destination Port after deduplicating, rows that differed only by port stay in "
        "the table as separate rows. After the port is gone they become copies, and those copies "
        "can leak across the split. Median imputation, constant-column removal and scaling learn "
        "from the data. Label repair, clipping, flag columns, log1p and the split do not. A "
        "learned step fitted on all rows would carry test information into training."
    )

    doc.add_heading("3.2 Classical baselines", 2)
    doc.add_paragraph(
        "Both baselines use the same 64 features and the same splits as the MLP. We tuned on a "
        "stratified sample of 200,000 training rows by validation PR-AUC, then refitted the "
        "chosen model on the full training set. Logistic regression used class weights. We tried "
        "C = 0.01, 0.1, 1.0 and 10.0. Validation PR-AUC was 0.9693, 0.9741, 0.9763 and 0.9766. "
        "The best value was C = 10.0. For boosting we tried learning rate 0.05 or 0.10, 31 or 63 "
        "leaves, and 100 or 200 iterations. All five settings scored between 0.9998 and 0.9999. "
        "The best setting was learning rate 0.1, 63 leaves and 100 iterations. Full search "
        "screenshots are in Figures A9 and A10."
    )
    doc.add_paragraph(
        "Logistic regression tells us how far a linear model can go on these features. Boosting "
        "tells us how far a strong tabular model can go. If the MLP cannot beat boosting, the "
        "neural net is hard to justify on cost. Tree models often do well on flow tables because "
        "the features are already counts, rates and flags. A tree can split on a threshold such "
        "as packet count or duration without needing a smooth linear boundary."
    )

    doc.add_heading("3.3 MLP in PyTorch", 2)
    doc.add_paragraph(
        "We wrote the MLP and the training loop ourselves. The network is 64-128-64-1, with "
        "batch normalisation, ReLU and dropout 0.2 after each hidden layer. The model has "
        "17,025 parameters. We trained with Adam, learning rate 0.001 and weight decay 1e-5, "
        "batch size 2,048, at most 30 epochs, and patience 5. Early stopping used validation "
        "PR-AUC. Training ran on Apple MPS."
    )
    doc.add_paragraph(
        "The cleaned training set has 1,304,087 benign rows and 235,325 attack rows. We used "
        "BCEWithLogitsLoss with pos_weight = 5.5416, the training ratio of benign rows to "
        "attack rows. Across seeds 42, 43 and 44, validation PR-AUC was 0.999802, 0.999772 and "
        "0.999770. The mean is 0.999781 and the standard deviation is 0.000018. Training took "
        "175.0 s, 195.6 s and 136.0 s. Figure 1 shows the seed 42 curves."
    )
    add_picture(doc, FIG2, 3.5)
    caption(doc, "Figure 1. Seed 42 training and validation loss, and validation PR-AUC, by epoch.")
    doc.add_paragraph(
        "pos_weight multiplies the loss on attack rows, so a missed attack costs more than a "
        "false alarm. Early stopping uses validation PR-AUC because the test set must stay "
        "unused until the final score. The seed spread on PR-AUC is only 0.000018. That is "
        "smaller than the gap between the MLP and boosting, and much smaller than the gap to "
        "logistic regression. A difference smaller than this seed noise would not be a real ranking."
    )

    doc.add_heading("4. Results", 1)
    doc.add_paragraph(
        "We chose one threshold per model on the validation set. The rule was the highest "
        "recall while keeping validation FPR at or below 0.1%. The frozen thresholds were "
        "0.98995 for logistic regression, 0.32540 for boosting and 0.80919 for the MLP. We then "
        "scored each model once on the test set. Table 2 is that comparison. PR-AUC is the "
        "primary metric. Figure 2 shows the confusion matrix and the precision-recall curves."
    )
    doc.add_paragraph("Table 2. Test results with thresholds frozen from validation")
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
        "The MLP has the highest test PR-AUC, 0.99978. Boosting is close at 0.99899 and has a "
        "slightly higher F1 and recall. Logistic regression keeps a similar FPR, but recall "
        "falls to 0.696. Accuracy is 0.9982 for the MLP, 0.9989 for boosting and 0.9527 for "
        "logistic regression. A model that always predicts BENIGN would already get 84.7% "
        "accuracy on this cleaned test set."
    )
    add_picture(doc, FIG3, 3.5)
    caption(doc, "Figure 2. MLP confusion matrix on the test set, and test precision-recall curves for the three models.")
    doc.add_paragraph(
        "The MLP confusion matrix is TN 279,177, FP 270, FN 308 and TP 50,119. Table 3 gives "
        "recall for each attack label. Heartbleed, SQL Injection and Infiltration have only 2, "
        "3 and 6 test rows, so we report counts and do not draw a conclusion from them."
    )
    doc.add_paragraph("Table 3. MLP recall on each attack label in the test set")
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
        "Missed attacks are short: median duration 232 microseconds, and 89.9% of false negatives "
        "have at most five packets. False positives include long benign flows with few packets. "
        "Dropping the 161 float32-matched test rows leaves MLP PR-AUC at 0.99978."
    )
    doc.add_paragraph(
        "On PR-AUC the MLP is the best model. Boosting trains in 46 s instead of 175 s and has a "
        "slightly better F1, so the extra MLP cost is hard to justify. Logistic regression is "
        "cheapest, but it misses too many attacks at the 0.1% FPR rule."
    )
    doc.add_paragraph(
        "PR-AUC is the primary metric because the classes are imbalanced. Logistic regression "
        "still has 95.3% accuracy while missing 15,325 test attacks. The MLP test FPR is 0.000966, "
        "about 966 false alarms per million benign flows, or about 818 false alarms per million "
        "mixed flows with the same benign share as our test set. The vendor claim of 99.9% "
        "accuracy is not meaningful by itself. Our MLP already has 99.82% accuracy, and that "
        "number hides the 308 missed attacks."
    )

    doc.add_heading("5. Leakage experiment", 1)
    doc.add_paragraph(
        "The naive pipeline keeps duplicates, splits the raw 2,830,743 rows at random with seed 42, "
        "and fits the scaler on all rows. It uses the same boosting settings as Task 3. In the naive "
        "test set, 58,491 rows (13.78%) have an exact copy in training. See Figures A17 and A18."
    )
    doc.add_paragraph("Table 4. Clean boosting versus the naive pipeline")
    add_table(
        doc,
        ["Pipeline", "PR-AUC", "F1", "Precision", "Recall", "FPR", "Accuracy"],
        [
            ["Clean", "0.99899", "0.99643", "0.99490", "0.99796", "0.00092", "0.99891"],
            ["Naive", "0.99905", "0.99672", "0.99568", "0.99776", "0.00106", "0.99871"],
        ],
    )
    doc.add_paragraph(
        "Precision moved the most, by 0.078 percentage points. The test sets are different, because "
        "cleaning removed many PortScan copies. We still must not report the naive scores as the "
        "real result. The model was tested on rows it had already seen, and the scaler had already "
        "seen every row. A reviewer can ask whether duplicates were removed before the split, "
        "whether the scaler was fitted on train only, and whether any test hash also appears in train."
    )

    doc.add_heading("6. Discussion and limitations", 1)
    doc.add_paragraph(
        "These scores come from a lab testbed, so they may not hold on a real company network. "
        "After we dropped the port, the test set has only 278 PortScan flows, and the three rare "
        "labels have too few test rows. Engelen et al. report labelling errors [1]. Earlier "
        "notebooks already scored some test rows. Timings are from one Apple Silicon machine."
    )

    doc.add_heading("7. Conclusion", 1)
    doc.add_paragraph(
        "We audited CIC-IDS2017, cleaned it, and trained three detectors with no shared cleaned "
        "feature hashes across splits. The MLP reached test PR-AUC 0.99978 and missed 308 of "
        "50,427 attacks. Boosting was close and cheaper. A 99.9% accuracy claim is easy on this data."
    )

    doc.add_page_break()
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
    for path, cap in SHOTS:
        add_picture(doc, path, 6.2)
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
