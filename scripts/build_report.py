#!/usr/bin/env python3
"""Build the MFE411TC report from the official template and analysis outputs."""

from __future__ import annotations

import argparse
import json
import math
import re
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


TITLE = (
    "Machine-Learning Analysis of Grinding-Disc Wear and "
    "Polariser Foreign-Material Defects in a PFA Production Line"
)

ABSTRACT = (
    "This study tests whether process settings can predict a PFA "
    "foreign-material defect in the polariser-attachment step. The source file "
    "has 2,798 records, one binary defect result (Y), and 23 process inputs "
    "(X). I removed 242 exact duplicate rows, one constant input, and three "
    "pairs of identical columns. The model sample has 2,556 rows and 19 inputs. "
    "I compared logistic regression, random forest, and histogram gradient "
    "boosting. I used a random holdout, ten production blocks, and a final-"
    "period holdout. The two current B-disc use counts were the main signals. "
    "TFT-B and CF2-B lowered precision-recall AUC by 0.255 and 0.242 when I "
    "shuffled each input. Both counters above 50,000 and 60,000 had a 91.4% "
    "defect rate (95% CI 88.8-93.5%). Random-holdout scores were close to 1.0. "
    "Final-period scores were lower. The result supports a joint wear alert. "
    "It does not prove that replacing a disc will cause the same defect drop."
)

KEYWORDS = (
    "Predictive maintenance; grinding-disc wear; foreign-material defects; "
    "manufacturing analytics; threshold monitoring"
)

SECTIONS: list[tuple[str, str | list[str]]] = [
    (
        "Introduction",
        [
            "A PFA foreign-material defect causes rework and lost yield. The case "
            "shows a four-month average defect ratio of 1.28%, a target below "
            "0.8%, and a stretch target below 0.6% [1]. A plant engineer needs "
            "a signal before the next defective unit. A high score from old "
            "records does not answer that need.",
            "Grinding discs clean the cell surface by contact. The surface gets "
            "smoother with use. It can also lose particles as the pattern "
            "becomes tired. The file also records pressure, airflow, knife "
            "settings, compensation, and press-in volume. One simple correlation "
            "cannot rank these inputs well. I build a simple baseline, test "
            "more flexible models, and check each result over different "
            "production blocks. I then use the strongest result to suggest a "
            "wear alert that an engineer can check.",
        ],
    ),
    (
        "Problem Definition and Objectives",
        [
            "The task is to estimate the chance that Y equals one. This value "
            "means a PFA defect was recorded. The user is a process or "
            "equipment engineer. This user must choose when to inspect, warn, "
            "clean, or replace a disc. Y is binary. It is not a yield "
            "percentage. A classifier fits the task. Accuracy alone does not.",
            "The study has four goals. First, I set a no-information baseline. "
            "Second, I compare linear, tree, and boosted-tree models. Third, I "
            "rank X with permutation. This shows which inputs matter when "
            "other inputs are held constant in the model. Fourth, I turn the "
            "main wear result into a simple alert rule. The rule keeps a "
            "human check before any line stop.",
            "I use ROC-AUC to score ranking. I use PR-AUC because only 26.7% of "
            "raw records are defective. F1, precision, and recall show the "
            "trade-off at a 0.5 cut-off. The Brier score shows whether the "
            "predicted chance is close to the observed defect rate. Balanced "
            "accuracy prevents a model from looking good when it always "
            "predicts the majority class.",
        ],
    ),
    (
        "Dataset Description",
        [
            "The source file has 2,798 rows and 24 columns. There are 23 inputs "
            "and one target. The target has 2,051 non-defects and 747 defects. "
            "The raw defect rate is 26.7%. No cell is missing. All inputs are "
            "numeric. The inputs cover TFT and CF2 grinding, air knives, water "
            "knives, feeding pressure, vacuum setting, and use counts for four "
            "discs. The use counts are the clearest wear measures.",
            "I found 242 exact duplicate rows. That is 8.7% of the file. I "
            "removed them. If I did not, the same record could appear in both "
            "training and test data. Three input pairs were also identical in "
            "every row. They were TFT and CF2 speed, downwind knife 1 and "
            "up-feeding pressure, and downwind knife 4 and down-water "
            "pressure. TFT grinding times was constant. I kept one column "
            "from each repeated pair and removed the constant column. This "
            "left 19 inputs.",
            "The cleaned sample has 2,556 rows and 699 defects. Its defect "
            "rate is 27.3%. TFT and CF2 pressure have a high link (r = 0.981). "
            "Their length settings also have a high link (r = 0.997). I kept "
            "both settings because the file treats them as separate process "
            "adjustments. I shuffled linked inputs as groups when I ranked "
            "their effect.",
            "The data are records, not a planned experiment. Several settings "
            "take only a few values. This helps the model compare clear "
            "states. It also means many rows share the same setup. A high "
            "score can come from these repeated states. The grouped shuffles "
            "and time tests reduce the chance that one repeated input drives "
            "the result. They do not create new experiments. The file also "
            "has no lot number or product mix. A new product can change the "
            "defect rate for reasons that are not in X.",
            "The file has no timestamp, machine ID, product ID, or operator "
            "ID. Row order is the only time clue. The defect rate and disc "
            "counts change through the file. A random test can place nearby "
            "production states in both training and test. This makes the test "
            "too easy. I add block and final-period tests to show the size of "
            "this problem.",
        ],
    ),
    (
        "Methodology",
        [
            "I start with a data check. I remove exact rows, constant inputs, "
            "and repeated columns. I do not fill missing values because none "
            "exist. I do not remove extreme process settings. An extreme "
            "setting can be a real plant condition. I fix the seed at 42 and "
            "save the 80/20 split, thresholds, package versions, and file hash. "
            "This lets another user run the same steps.",
            "The prior model always predicts the base defect rate. This sets "
            "the weakest baseline. Logistic regression uses standardised "
            "inputs and a small L2 penalty. It shows a simple linear link. A "
            "500-tree random forest can learn groups and cut-offs. Gradient "
            "boosting uses 250 rounds and 15 leaf nodes. It can learn more "
            "complex links. I keep the same model settings in every test.",
            "I use three tests. The stratified 80/20 test mixes similar rows. "
            "The ten-block test puts 2,556 rows into ten row-order blocks. It "
            "holds out one block at a time. This checks a wider range of "
            "production states. The final 20% test uses only later rows as "
            "test data. This is the closest test for use on a new period. I "
            "report a low score if the result does not hold.",
            "I rank inputs with permutation. I shuffle one input and measure "
            "the drop in PR-AUC. I also shuffle linked inputs as one group. "
            "This stops one member of a near-duplicate pair from taking all "
            "the credit. I report tree impurity as a second check. I then "
            "group rows by the CF2-B 50,000 and TFT-B 60,000 limits. I give "
            "the defect rate and a Wilson 95% interval for each group. The "
            "limits match the case action [1].",
            "I set every model option before I view each test. I do not tune "
            "on the final period. I use the final test once. The random split "
            "has the same defect rate in train and test because I use a "
            "stratified split. The split is 80/20. The seed is 42. Another "
            "seed can move one score a little. For plant use, a new team "
            "should rerun the same pipeline on a later window. That run "
            "should store the source file hash, code commit, row count, and "
            "date range.",
            "I used every cleaned row. A row can be in training for one block "
            "and in test for another block. This is normal in block testing. "
            "The final-period split is stricter. A row in the last 20% is "
            "never in its training set. This gives a clearer view of use on a "
            "later period.",
        ],
    ),
    (
        "Experiments and Results",
        [
            "The random test gave very high scores. Logistic regression reached "
            "ROC-AUC 0.958 and PR-AUC 0.914. Random forest reached 0.9999 and "
            "0.9997. Gradient boosting reached 0.9999 and 0.9998. These scores "
            "show that similar rows are easy to separate. They do not show "
            "that the model will work in a new period. The prior model has "
            "ROC-AUC 0.5, PR-AUC 0.273, and 72.7% accuracy. It finds no defect.",
            "The final-period test gave a different result. Logistic regression "
            "kept ROC-AUC 0.813 and PR-AUC 0.889. Its recall was 92.7% and its "
            "precision was 69.9%. Random forest fell to ROC-AUC 0.413 and "
            "PR-AUC 0.714. Gradient boosting reached 0.711 and 0.867. Its "
            "predicted chance was too low. The final period has a 69.1% defect "
            "rate. Training data have a 16.9% rate. The old cut-off and chance "
            "scale do not fit the new period. A logistic model with only wear "
            "counts ranked the final period better. It had ROC-AUC 0.917 and "
            "PR-AUC 0.973. Its Brier score was still poor at 0.294. Wear counts "
            "are useful signals. Their chance scale needs a new check.",
            "The ten-block test gave ROC-AUC 0.917 for logistic regression, "
            "0.911 for random forest, and 0.981 for gradient boosting. PR-AUC "
            "was 0.821, 0.843, and 0.948. The scores are strong over most "
            "blocks. The last block was still hard. Gradient-boosting ROC-AUC "
            "fell to 0.396 when that block was unseen. The block test shows "
            "that the model can work over many states. It does not remove the "
            "risk from a new period.",
            "Accuracy can hide the defect result. The data have more non-"
            "defect rows than defect rows. The prior model gets 72.7% "
            "accuracy and finds no defect. This is why PR-AUC and recall are "
            "needed. Tree models give the best random score. Logistic "
            "regression gives a lower random score. It still gives the more "
            "stable final-period rank and is easier to audit. I keep it as "
            "the reference model. I do not present the boosted tree as a "
            "ready plant controller.",
            "The input ranking supports the case idea. Shuffling TFT-B lowered "
            "test PR-AUC by 0.255. Shuffling CF2-B lowered it by 0.242. The "
            "next inputs were TFT-A at 0.019 and CF2 press-in volume at 0.011. "
            "No other single input passed 0.002. The grouped test gave a "
            "clearer result. The current B-disc pair lowered PR-AUC by 0.618 "
            "when shuffled together. The A-disc pair lowered it by 0.043. "
            "Press-in volume lowered it by 0.011. Tree impurity gave the same "
            "top two. It put 37.2% on TFT-B, 32.0% on CF2-B, 11.8% on press-in "
            "volume, and 7.6% on TFT-A.",
            "The counter limits give a simple action view. When neither count "
            "passed its limit, 45 of 1,001 rows were defects (4.5%; 95% CI "
            "3.4-6.0%). TFT-B alone above 60,000 had 0 defects in 200 rows. "
            "CF2-B alone above 50,000 had 143 defects in 796 rows (18.0%; 95% "
            "CI 15.5-20.8%). When both counts were high, 511 of 559 rows were "
            "defects (91.4%; 95% CI 88.8-93.5%). This group has 91.4% "
            "precision and 73.1% recall. CF2-B alone raises recall to 93.6% "
            "but lowers precision to 48.3%. The joint rule fits a staged alert "
            "better than a single hard stop.",
        ],
    ),
    (
        "Discussions",
        [
            "The main result is a link between the two B-disc counts and the "
            "binary defect result. The link is the same in single and grouped "
            "permutation. It is also the same in tree impurity. This gives a "
            "clear domain message. Current wear is more useful than the other "
            "measured settings for this data set.",
            "The random score should not be used as the expected plant result. "
            "Rows close in production order have similar values. A random test "
            "mixes these rows. This makes the task easy. The final-period test "
            "is harder. CF2-B wear rises over time. TFT-B wear resets and "
            "moves in a less even way. A tree model can only copy ranges it "
            "has seen. It cannot extend a trend into a new counter range. This "
            "explains the large score drop.",
            "The data do not prove cause. A used disc may add particles. The "
            "counter can also stand for time, maintenance, product mix, and "
            "other process changes. A high defect rate in a high-counter "
            "period can come from wear or from another hidden change. The safe "
            "claim is that the counts have a strong useful link. A planned "
            "replacement test is needed to show cause. That test should fix "
            "the outcome, check that crews follow the limit, and compare the "
            "next period with a stable reference.",
            "The 91.4% group rate does not mean that a new rule will remove "
            "91.4% of all defects. It describes the rows seen under the current "
            "process. The rule should begin with a plan for replacement when "
            "either count nears its limit. Both counts high should trigger a "
            "quick check. A hard stop should stay with equipment control until "
            "a future-period test supports more action.",
            "A false alert also has a cost. The CF2-only group has 796 rows "
            "and an 18.0% defect rate. A rule that acts on CF2 alone catches "
            "93.6% of defects. It also sends many good rows to inspection. "
            "The both-high group is much more precise. It catches 73.1% of "
            "defects. A two-stage alert can use this trade-off. Plan a disc "
            "change when one count nears the limit. Use a quick check when "
            "both counts are high. If a missed defect costs much more than a "
            "check, a plant can use a lower one-counter limit. It should "
            "report the added check load.",
            "The file still holds process details. It should stay in the "
            "approved module space. No one should post Cut.csv on GitHub or "
            "send it to a public AI service. The code uses grouped tables and "
            "does not share row-level inputs. A real plant should also log the "
            "threshold, code version, alert, check result, and replacement "
            "event. This record can show if a future change in defects comes "
            "from the rule or from another process shift.",
        ],
    ),
]

AI_DECLARATION = (
    "I used generative AI to help draft code, simplify the text, and prepare "
    "figures. I must check the final claims and remain responsible for all "
    "decisions. I ran the analysis on the supplied CSV. I did not invent data, "
    "results, or citations."
)

REFERENCES = [
    "AU Optronics Corporation, “PFA Y-yx Full-Factor Analysis - Inline Chinese-English Bilingual Edition,” case presentation supplied for MFE411TC Case 2, 2020.",
    "L. Breiman, “Random forests,” Machine Learning, vol. 45, no. 1, pp. 5-32, 2001.",
    "F. Pedregosa et al., “Scikit-learn: Machine learning in Python,” Journal of Machine Learning Research, vol. 12, pp. 2825-2830, 2011.",
    "J. Davis and M. Goadrich, “The relationship between precision-recall and ROC curves,” in Proc. 23rd International Conference on Machine Learning, 2006, pp. 233-240.",
    "C. Bergmeir and J. M. Benítez, “On the use of cross-validation for time series predictor evaluation,” Information Sciences, vol. 191, pp. 192-213, 2012.",
    "G. James, D. Witten, T. Hastie, and R. Tibshirani, An Introduction to Statistical Learning, 2nd ed. New York, NY, USA: Springer, 2021.",
]


def set_cell_shading(cell, fill: str) -> None:
    """Set a table-cell background colour."""
    properties = cell._tc.get_or_add_tcPr()
    shading = properties.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        properties.append(shading)
    shading.set(qn("w:fill"), fill)


def set_cell_borders(cell) -> None:
    """Apply light-gray borders to all four cell edges."""
    properties = cell._tc.get_or_add_tcPr()
    borders = properties.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        properties.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:color"), "D9D9D9")


def set_repeat_table_header(row) -> None:
    """Mark a table row as a repeating header."""
    properties = row._tr.get_or_add_trPr()
    repeat = OxmlElement("w:tblHeader")
    repeat.set(qn("w:val"), "true")
    properties.append(repeat)


def format_table(table, font_size: float = 7.5) -> None:
    """Apply consistent academic table formatting."""
    table.autofit = True
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_borders(cell)
            if row_index == 0:
                set_cell_shading(cell, "1F4E78")
            elif row_index % 2 == 0:
                set_cell_shading(cell, "EAF1F7")
            else:
                set_cell_shading(cell, "FFFFFF")
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER
                    if row_index == 0
                    else WD_ALIGN_PARAGRAPH.LEFT
                )
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(font_size)
                    run.font.color.rgb = (
                        RGBColor(255, 255, 255)
                        if row_index == 0
                        else RGBColor(0, 0, 0)
                    )
                    run.font.bold = row_index == 0
    set_repeat_table_header(table.rows[0])


def add_body_paragraph(document: Document, text: str) -> None:
    """Add one justified 10-point report paragraph."""
    paragraph = document.add_paragraph(style="IEEE Paragraph")
    paragraph.paragraph_format.space_after = Pt(2.5)
    paragraph.paragraph_format.line_spacing = 1.0
    paragraph.paragraph_format.first_line_indent = Inches(0.12)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)


def add_heading(document: Document, text: str, level: int = 1) -> None:
    """Add a numbered IEEE section heading using the template styles."""
    style = "IEEE Heading 1" if level == 1 else "IEEE Heading 2"
    paragraph = document.add_paragraph(style=style)
    paragraph.paragraph_format.space_before = Pt(6 if level == 1 else 4)
    paragraph.paragraph_format.space_after = Pt(3 if level == 1 else 2)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.font.bold = False
    run.font.italic = level > 1
    if level == 1:
        run.font.small_caps = True


def add_figure(document: Document, image_path: Path, caption: str) -> None:
    """Insert a centred column-width figure and caption."""
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(3)
    paragraph.paragraph_format.space_after = Pt(1)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run()
    shape = run.add_picture(str(image_path), width=Inches(3.15))
    shape._inline.docPr.set("descr", caption)
    shape._inline.docPr.set("title", caption[:80])

    caption_paragraph = document.add_paragraph()
    caption_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption_paragraph.paragraph_format.space_after = Pt(5)
    caption_run = caption_paragraph.add_run(caption)
    caption_run.font.name = "Times New Roman"
    caption_run.font.size = Pt(8)
    caption_run.font.small_caps = True


def add_caption(document: Document, text: str) -> None:
    """Add a table caption centred above the table."""
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(8)
    run.font.small_caps = True


def set_columns(section, count: int, spacing_twips: int = 240) -> None:
    """Set equal-width columns for a Word section."""
    columns = section._sectPr.xpath("./w:cols")
    target = columns[0] if columns else OxmlElement("w:cols")
    if not columns:
        section._sectPr.append(target)
    target.set(qn("w:num"), str(count))
    target.set(qn("w:space"), str(spacing_twips))
    target.set(qn("w:equalWidth"), "1")


def remove_template_sample(document: Document) -> None:
    """Keep the official cover and declaration pages, removing the sample paper."""
    body = document.element.body
    children = list(body.iterchildren())
    # Element 43 contains the official cover/declaration section break and must
    # remain. The sample title starts at element 44.
    for child in children[44:]:
        if child.tag == qn("w:sectPr"):
            continue
        body.remove(child)

    certificate = document.tables[1]
    certificate.cell(1, 0).text = "[Student Name]"
    certificate.cell(1, 1).text = "[Student ID]"
    certificate.cell(3, 0).text = "School of Intelligent Manufacturing Ecosystem"
    certificate.cell(3, 1).text = "[Student Email]"
    for row in certificate.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)


def build_report(template: Path, results_dir: Path, output_docx: Path) -> int:
    """Build the DOCX and return the counted report-body word count."""
    results_dir = results_dir.resolve()
    output_docx.parent.mkdir(parents=True, exist_ok=True)

    metrics = pd.read_csv(results_dir / "metrics.csv")
    importance = pd.read_csv(results_dir / "feature_importance_individual.csv")
    grouped_importance = pd.read_csv(results_dir / "feature_importance_grouped.csv")

    document = Document(template)
    remove_template_sample(document)

    cover_section = document.sections[0]
    set_columns(cover_section, 1)

    front_section = document.sections[-1]
    front_section.page_width = Cm(21.0)
    front_section.page_height = Cm(29.7)
    front_section.left_margin = Cm(1.4)
    front_section.right_margin = Cm(1.4)
    front_section.top_margin = Cm(1.8)
    front_section.bottom_margin = Cm(1.8)
    set_columns(front_section, 1)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(4)
    title.paragraph_format.space_after = Pt(10)
    title_run = title.add_run(TITLE)
    title_run.font.name = "Times New Roman"
    title_run.font.size = Pt(24)
    title_run.font.color.rgb = RGBColor(0, 0, 0)

    author = document.add_paragraph()
    author.alignment = WD_ALIGN_PARAGRAPH.CENTER
    author.paragraph_format.space_after = Pt(2)
    author_run = author.add_run("[Student Name]")
    author_run.font.name = "Times New Roman"
    author_run.font.size = Pt(11)

    affiliation = document.add_paragraph()
    affiliation.alignment = WD_ALIGN_PARAGRAPH.CENTER
    affiliation.paragraph_format.space_after = Pt(2)
    affiliation_run = affiliation.add_run(
        "School of Intelligent Manufacturing Ecosystem, Xi’an Jiaotong-Liverpool University"
    )
    affiliation_run.font.name = "Times New Roman"
    affiliation_run.font.size = Pt(10)
    affiliation_run.font.italic = True

    email = document.add_paragraph()
    email.alignment = WD_ALIGN_PARAGRAPH.CENTER
    email.paragraph_format.space_after = Pt(10)
    email_run = email.add_run("[Student Email]")
    email_run.font.name = "Courier New"
    email_run.font.size = Pt(9)

    abstract = document.add_paragraph(style="IEEE Abtract")
    abstract.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    abstract.paragraph_format.space_after = Pt(6)
    abstract_lead = abstract.add_run("Abstract— ")
    abstract_lead.font.name = "Times New Roman"
    abstract_lead.font.size = Pt(9)
    abstract_lead.font.bold = True
    abstract_text = abstract.add_run(ABSTRACT)
    abstract_text.font.name = "Times New Roman"
    abstract_text.font.size = Pt(9)

    keywords = document.add_paragraph()
    keywords.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    keywords.paragraph_format.space_after = Pt(8)
    keywords_lead = keywords.add_run("Keywords— ")
    keywords_lead.font.name = "Times New Roman"
    keywords_lead.font.size = Pt(9)
    keywords_lead.font.italic = True
    keywords_text = keywords.add_run(KEYWORDS)
    keywords_text.font.name = "Times New Roman"
    keywords_text.font.size = Pt(9)

    # Start the two-column body as a continuous section after the front matter.
    body_section = document.add_section(WD_SECTION.CONTINUOUS)
    body_section.page_width = Cm(21.0)
    body_section.page_height = Cm(29.7)
    body_section.left_margin = Cm(1.4)
    body_section.right_margin = Cm(1.4)
    body_section.top_margin = Cm(1.8)
    body_section.bottom_margin = Cm(1.8)
    set_columns(body_section, 2, 240)

    body_words: list[str] = [ABSTRACT, KEYWORDS]
    for heading, paragraphs in SECTIONS:
        add_heading(document, heading, level=1)
        body_words.append(heading)
        if isinstance(paragraphs, str):
            paragraphs = [paragraphs]
        for paragraph in paragraphs:
            add_body_paragraph(document, paragraph)
            body_words.append(paragraph)

            if heading == "Dataset Description" and paragraph.startswith(
                "I found 242"
            ):
                add_caption(document, "TABLE I. DATA AUDIT SUMMARY")
                audit_table = document.add_table(rows=7, cols=2)
                values = [
                    ("Measure", "Result"),
                    ("Raw observations", "2,798"),
                    ("Raw inputs / missing cells", "23 / 0"),
                    ("Exact duplicate rows", "242 (8.7%)"),
                    ("Constant / duplicate columns", "1 / 3"),
                    ("Modelling rows and inputs", "2,556 / 19"),
                    ("Defect records / rate", "699 / 27.3%"),
                ]
                for row_index, (left, right) in enumerate(values):
                    audit_table.cell(row_index, 0).text = left
                    audit_table.cell(row_index, 1).text = right
                format_table(audit_table, font_size=7.5)

            if heading == "Experiments and Results" and paragraph.startswith(
                "The random test"
            ):
                add_figure(
                    document,
                    results_dir / "figures" / "fig1_use_count_risk.png",
                    "Fig. 1. Defect rate across equal-frequency deciles of CF2-B and TFT-B disc use. Shaded bands show Wilson 95% intervals.",
                )

            if heading == "Experiments and Results" and paragraph.startswith(
                "The final-period test"
            ):
                add_figure(
                    document,
                    results_dir / "figures" / "fig5_temporal_shift.png",
                    "Fig. 2. Production-order blocks show a rising defect rate alongside substantial changes in disc-use counters.",
                )
                add_figure(
                    document,
                    results_dir / "figures" / "fig2_model_performance.png",
                    "Fig. 3. Stratified and temporal ROC-AUC and PR-AUC for the three fitted models.",
                )

            if heading == "Experiments and Results" and paragraph.startswith(
                "The input ranking"
            ):
                add_figure(
                    document,
                    results_dir / "figures" / "fig3_feature_importance.png",
                    "Fig. 4. Mean drop in PR-AUC after permutation; bars show one standard deviation.",
                )

            if heading == "Experiments and Results" and paragraph.startswith(
                "The counter limits"
            ):
                add_figure(
                    document,
                    results_dir / "figures" / "fig4_threshold_groups.png",
                    "Fig. 5. Defect rate for the four combinations of the CF2-B 50,000 and TFT-B 60,000 counter thresholds.",
                )

    add_heading(document, "Generative AI Declaration", level=1)
    add_body_paragraph(document, AI_DECLARATION)
    body_words.append(AI_DECLARATION)

    add_heading(document, "References", level=1)
    for reference in REFERENCES:
        paragraph = document.add_paragraph(style="IEEE Reference Item")
        paragraph.paragraph_format.left_indent = Inches(0.16)
        paragraph.paragraph_format.first_line_indent = Inches(-0.16)
        paragraph.paragraph_format.space_after = Pt(1)
        run = paragraph.add_run(reference)
        run.font.name = "Times New Roman"
        run.font.size = Pt(8)

    add_heading(document, "Appendix", level=1)
    paragraph = document.add_paragraph(style="IEEE Paragraph")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run(
        "Reproducible Python source code: "
        "https://github.com/patto726/mfe411tc-case2-production-cut"
    )
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)

    second = document.add_paragraph(style="IEEE Paragraph")
    second.alignment = WD_ALIGN_PARAGRAPH.LEFT
    second_run = second.add_run(
        "The repository must remain private or contain code only. Do not upload Cut.csv, "
        "restricted case documents, credentials, or private absolute paths."
    )
    second_run.font.name = "Times New Roman"
    second_run.font.size = Pt(10)

    document.save(output_docx)
    words = re.findall(r"\b[\w’'-]+\b", " ".join(body_words))
    return len(words)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the MFE411TC report DOCX.")
    parser.add_argument("--template", required=True, type=Path)
    parser.add_argument("--results", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    word_count = build_report(args.template, args.results, args.output)
    count_path = args.output.parent / "word_count.json"
    count_path.write_text(
        json.dumps(
            {
                "counted_content": "abstract, keywords, section headings, body text, and AI declaration",
                "excluded_content": "cover, tables, figure captions, references, appendix, and code",
                "word_count": word_count,
                "allowed_range": [2250, 2750],
                "within_allowed_range": 2250 <= word_count <= 2750,
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    print(f"Report created: {args.output}")
    print(f"Counted report body words: {word_count}")


if __name__ == "__main__":
    main()
