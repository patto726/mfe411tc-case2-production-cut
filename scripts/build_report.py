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
    "This study examines a recurrent foreign-material defect in the polariser "
    "attachment step of a production line. The supplied production record "
    "contains 2,798 observations, one binary defect outcome (Y), and 23 "
    "grinding, airflow, pressure, and disc-use variables (X). After removing "
    "242 exact duplicate rows, one constant input, and three pairs of exactly "
    "duplicated process columns, 2,556 records and 19 features remained. "
    "Logistic regression provided an interpretable reference model, while "
    "random forest and histogram gradient boosting tested nonlinear and "
    "threshold effects. Stratified holdout, ten-block cross-validation, and a "
    "production-order temporal holdout separated interpolation performance "
    "from out-of-period performance. The two current B-disc use counts were "
    "dominant: permuting TFT-B and CF2-B reduced held-out precision-recall AUC "
    "by 0.255 and 0.242, respectively. When both exceeded the operating limits "
    "of 50,000 and 60,000, the observed defect rate was 91.4% (95% CI "
    "88.8-93.5%). Random holdout scores approached 1.0, but final-period "
    "performance declined substantially. The defensible conclusion is that "
    "joint disc-use monitoring is a strong early-warning signal, not proof of "
    "causation. A staged warning and replacement rule should therefore be "
    "validated prospectively before automated use."
)

KEYWORDS = (
    "Predictive maintenance; grinding-disc wear; foreign-material defects; "
    "manufacturing analytics; threshold monitoring"
)

SECTIONS: list[tuple[str, str | list[str]]] = [
    (
        "Introduction",
        [
            "Foreign-material defects reduce yield and create rework in precision manufacturing. "
            "The case record concerns the PFA cleaning and polariser-attachment process. "
            "The business presentation describes a four-month average PFA foreign-material ratio "
            "of 1.28%, an improvement target below 0.8%, and a stretch target below 0.6% "
            "[1]. The practical question is not only whether a defect can be predicted, but "
            "which process conditions deserve attention before another defective unit is produced.",
            "Grinding discs clean the cell surface through contact. Their surfaces become smoother "
            "as use increases, and surface fatigue can release particles. Repeated use therefore "
            "has a plausible relationship with foreign material. The supplied record also contains "
            "pressures, knife settings, compensation values, and press-in volume, so a single "
            "correlation is insufficient. A model must distinguish redundant inputs, estimate the "
            "joint contribution of process settings, and show whether good fit survives a change "
            "in production period.",
            "This report contributes a reproducible end-to-end pipeline rather than a single score. "
            "It audits data quality, removes duplicate observations before evaluation, compares "
            "interpretable and flexible classifiers, and reports three validation designs. The "
            "central finding is that disc-use counters dominate prediction, while the apparent "
            "near-perfect random holdout is optimistic because consecutive production states are "
            "highly similar. The analysis turns this limitation into a monitoring recommendation "
            "rather than an overconfident deployment claim.",
        ],
    ),
    (
        "Problem Definition and Objectives",
        [
            "The analytical problem is to estimate the probability that Y equals one, meaning that "
            "a PFA-related polariser foreign-material defect is recorded, from the measured X "
            "conditions. The intended users are process and equipment engineers who must decide "
            "when to inspect, clean, warn operators, or replace a disc. The outcome variable is "
            "binary because the supplied Y column contains only 0 and 1. It is not a continuous "
            "yield percentage, so a classifier is appropriate and accuracy alone is not.",
            "The first objective is to establish a simple reference model without disc-use "
            "counters and then add the wear signals. The second is to compare linear, bagged-tree, "
            "and boosted-tree models across complementary validation schemes. The third is to "
            "rank variables using model-agnostic permutation importance so the result is not "
            "dependent only on impurity-based tree importance. The fourth is to translate the "
            "dominant associations into a practical monitoring rule with explicit uncertainty and "
            "human control.",
            "The decision criterion prioritises discrimination and positive-class detection. "
            "ROC-AUC measures ranking across all thresholds. PR-AUC is more informative because "
            "only 26.7% of raw records are defective. F1, precision, and recall describe a "
            "fixed 0.5 threshold, while the Brier score checks probability calibration. Balanced "
            "accuracy is included because a model that predicts only the majority class can reach "
            "72.7% raw accuracy while detecting no defects.",
        ],
    ),
    (
        "Dataset Description",
        [
            "The source data contain 2,798 rows and 24 columns: 23 input variables and the binary "
            "target Y. There are 2,051 non-defect records and 747 defect records, giving a raw "
            "positive rate of 26.7%. No cell is missing, and every input is numeric. The variables "
            "describe TFT and CF2 grinding pressure, speed, compensation, press-in volume, wind "
            "knives, water knives, feeding pressure, vacuum-arm setting, and use counts for four "
            "discs. The four use counts are the physical wear indicators most directly related to "
            "the case narrative.",
            "The audit identified 242 exact duplicate rows, equal to 8.7% of the original data. "
            "These duplicates were removed because identical records could otherwise fall into "
            "both training and evaluation sets. Three pairs of columns were identical in every "
            "row: TFT and CF2 grinding speed; downwind knife 1 and up-feeding pressure; and "
            "downwind knife 4 and down-water pressure. One variable, TFT grinding times, was "
            "constant. Retaining the first member of each duplicate pair and removing the "
            "constant variable left 19 inputs. TFT and CF2 pressure (r = 0.981) and their length "
            "compensations (r = 0.997) were retained because they represent coupled but separately "
            "named settings; grouped permutation handled that redundancy during interpretation.",
            "After de-duplication, the modelling table contains 2,556 observations, 699 defects, "
            "and a 27.3% positive rate. The data do not include a timestamp, machine identifier, "
            "product identifier, or operator identifier. Production order is inferred from row "
            "order because the disc counters and defect rate move systematically through the file. "
            "This creates a substantial out-of-period evaluation risk that is central to the "
            "interpretation.",
        ],
    ),
    (
        "Methodology",
        [
            "The study follows the provided full-factor logic while making the validation explicit. "
            "Preparation first removes exact duplicate rows, constants, and redundant columns. "
            "No imputation or outlier deletion is performed because the data are complete and "
            "process-setting extremes may be valid operating states. Random seed 42, the 80/20 "
            "split, thresholds, software versions, and hashes are stored with the results for "
            "reproduction.",
            "A prior-probability classifier establishes the no-information baseline. Logistic "
            "regression with L2 regularisation, standardised inputs, and balanced class weights "
            "provides an interpretable linear reference. A 500-tree random forest with balanced "
            "subsample weights tests nonlinear interactions and threshold splits. Histogram "
            "gradient boosting with 250 iterations, 15 leaf nodes, shrinkage 0.05, and L2 "
            "regularisation tests a flexible boosted-tree model. The same model definitions are "
            "used across validation designs.",
            "Three evaluations answer different questions. A stratified 80/20 holdout measures "
            "interpolation among similar production states. Ten-block cross-validation assigns "
            "2,556 rows to ten contiguous production-order blocks and holds out each block once; "
            "this tests transfer across broad production states while still allowing later data "
            "to inform earlier-block predictions. A chronological 80/20 holdout trains on the "
            "first 80% of rows and evaluates the final 20%, which is the closest available proxy "
            "for future-period use. The gap between these results is treated as evidence about "
            "generalisation, not as a reason to select the most flattering score.",
            "Feature importance uses permutation on the stratified test set. Each feature is "
            "shuffled repeatedly and the resulting drop in PR-AUC is measured. Coupled variables "
            "are also permuted as groups so two near-duplicate settings do not appear important "
            "simply because the model can substitute one for the other. Random-forest impurity "
            "importance is reported as a secondary check. Finally, defect rates are calculated "
            "for all four combinations of CF2-B above 50,000 and TFT-B above 60,000, with Wilson "
            "95% confidence intervals. These thresholds match the countermeasure described in "
            "the case presentation [1].",
        ],
    ),
    (
        "Experiments and Results",
        [
            "The stratified holdout produced very high scores. Logistic regression reached "
            "ROC-AUC 0.958 and PR-AUC 0.914. Random forest reached 0.9999 and 0.9997, and "
            "gradient boosting reached 0.9999 and 0.9998. These values show that nearby records "
            "in the same production regime are highly separable, but they do not describe a new "
            "period. The prior baseline, by comparison, has ROC-AUC 0.5, PR-AUC 0.273, and "
            "72.7% accuracy while detecting no defects.",
            "The chronological holdout changes the conclusion. Logistic regression retained "
            "ROC-AUC 0.813 and PR-AUC 0.889, with 92.7% recall and 69.9% precision at threshold "
            "0.5. Random forest fell to ROC-AUC 0.413 and PR-AUC 0.714, while gradient boosting "
            "reached ROC-AUC 0.711 and PR-AUC 0.867 but had poor probability calibration. The "
            "final period has a 69.1% defect rate, far above the 16.9% training prevalence, so a "
            "threshold and probabilities learned from the earlier period transfer poorly. A "
            "wear-counter-only logistic model ranked the final period better, with ROC-AUC 0.917 "
            "and PR-AUC 0.973, but its Brier score remained weak at 0.294. The counters are useful "
            "signals, yet their probability scale requires recalibration when prevalence changes.",
            "Ten-block cross-validation produced ROC-AUC 0.917 for logistic regression, 0.911 "
            "for random forest, and 0.981 for gradient boosting. PR-AUC was 0.821, 0.843, and "
            "0.948, respectively. These scores are strong overall, but the last held-out block "
            "remained difficult: gradient-boosting ROC-AUC fell to 0.396 when that block was "
            "treated as unseen. Therefore, the block results show transfer across many states but "
            "do not eliminate the final-period extrapolation problem.",
            "Permutation importance confirms the domain hypothesis. Shuffling TFT-B use count "
            "reduced test PR-AUC by 0.255, and shuffling CF2-B reduced it by 0.242. The next "
            "largest effects were TFT-A use count at 0.019 and CF2 press-in volume at 0.011. "
            "No other individual variable exceeded 0.002. The grouped permutation results were "
            "even clearer: the current B-disc group reduced PR-AUC by 0.618 when shuffled, the "
            "current A-disc group by 0.043, and press-in volume by 0.011. Random-forest impurity "
            "importance assigned 37.2% to TFT-B, 32.0% to CF2-B, 11.8% to press-in volume, and "
            "7.6% to TFT-A. Both importance methods therefore agree on the leading pair.",
            "The threshold analysis converts the ranking into a conservative operating view. "
            "When neither counter exceeded its limit, 45 of 1,001 records were defective (4.5%; "
            "95% CI 3.4-6.0%). TFT-B alone above 60,000 produced 0 of 200 defects. CF2-B alone "
            "above 50,000 produced 143 of 796 defects (18.0%; 95% CI 15.5-20.8%). When both "
            "counters were above their limits, 511 of 559 records were defective (91.4%; 95% CI "
            "88.8-93.5%). The joint condition has 91.4% precision and 73.1% recall. CF2-B alone "
            "raises recall to 93.6% but lowers precision to 48.3%. This trade-off supports a "
            "tiered alert rather than a single unconditional shutdown rule.",
        ],
    ),
    (
        "Discussions",
        [
            "The evidence supports two conclusions at different levels. First, B-disc use counts "
            "are the strongest measured predictors of the binary defect outcome. Their dominance "
            "is stable across permutation methods, grouped permutation, and impurity importance. "
            "Second, random holdout scores should not be presented as expected factory performance. "
            "The production-order plot shows a rise in the final defect rate alongside rising "
            "CF2-B wear, while TFT-B has reset and nonlinear movement. Models trained on earlier "
            "ranges cannot extrapolate those changes reliably, especially tree models whose "
            "predictions flatten outside observed feature ranges.",
            "The observational design prevents a causal estimate. Using a disc for longer may "
            "increase particle risk, but the counters also encode time, maintenance cycles, "
            "product mix, and changing process states. A high defect rate in a high-counter "
            "period can therefore reflect both wear and unmeasured temporal factors. The correct "
            "claim is that the counters provide a strong, actionable association. Confirming the "
            "benefit of replacing at a selected limit requires an intervention period with "
            "predefined outcomes, compliance checks, and comparison against a stable reference.",
            "The threshold result is useful for decision support because it is transparent and "
            "easy to audit. A warning can be raised before both limits are reached, followed by "
            "engineering review or replacement at the hard limit. The 91.4% defect rate in the "
            "joint high group does not mean that 91.4% of all defects would disappear after an "
            "intervention. It describes historical records under the observed operating process. "
            "Automated model scores should remain secondary until calibration is updated with "
            "current-period data.",
            "Data governance matters because the record contains production conditions even "
            "without direct worker identifiers. The case data should remain in the approved "
            "module environment, should not be committed to GitHub, and should not be sent to "
            "public generative-AI services. Reported outputs should remain aggregated. Deployment "
            "also requires a human escalation path: a counter alert can trigger inspection, but "
            "an engineer should confirm equipment condition before stopping a line. Model inputs, "
            "thresholds, code version, and replacement events should be logged so future audits "
            "can separate model error from process change.",
            "A practical implementation should also distinguish three alert levels. A routine "
            "review can begin when either counter approaches its limit, the joint-warning state "
            "can require immediate inspection, and a hard stop can remain an equipment-control "
            "decision rather than an automatic model action. This layered response limits "
            "unnecessary interruptions when only one counter is high, because that state had "
            "mixed evidence: TFT-B alone showed no defect in the supplied sample, whereas CF2-B "
            "alone was associated with an 18.0% defect rate. The rule should be evaluated on "
            "future shifts with the same definitions, recorded replacement events, and a clear "
            "false-alert review. If the next period shows a lower defect rate after replacement, "
            "that result would provide stronger intervention evidence than the current "
            "cross-sectional association.",
        ],
    ),
    (
        "Conclusions",
        [
            "The analysis finds that current TFT-B and CF2-B grinding-disc use counts are the "
            "dominant measured signals for PFA foreign-material defects. The joint operating "
            "threshold produces a 91.4% observed defect rate across 559 records, while the group "
            "below both limits has a 4.5% defect rate. These results justify a staged warning and "
            "replacement policy tied to auditable counter events.",
            "The model comparison also shows why validation design matters. Stratified scores near "
            "1.0 measure interpolation among similar production states. Temporal performance is "
            "lower and calibration changes with defect prevalence. The recommended implementation "
            "is therefore a simple joint-wear alert with human confirmation, supported by periodic "
            "recalibration and prospective evaluation. The code, random seed, thresholds, and "
            "aggregate results are reproducible without redistributing the confidential source "
            "data.",
        ],
    ),
]

AI_DECLARATION = (
    "Generative AI support was used to draft code structure, improve language, and assist with "
    "visualisation. The author must review the submitted interpretation and remains responsible "
    "for all decisions. The reported analysis was executed against the supplied CSV; no data, "
    "results, or citations were fabricated."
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
                "The audit identified"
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
                "The stratified holdout"
            ):
                add_figure(
                    document,
                    results_dir / "figures" / "fig1_use_count_risk.png",
                    "Fig. 1. Defect rate across equal-frequency deciles of CF2-B and TFT-B disc use. Shaded bands show Wilson 95% intervals.",
                )

            if heading == "Experiments and Results" and paragraph.startswith(
                "The chronological holdout"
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
                "Permutation importance"
            ):
                add_figure(
                    document,
                    results_dir / "figures" / "fig3_feature_importance.png",
                    "Fig. 4. Mean drop in PR-AUC after permutation; bars show one standard deviation.",
                )

            if heading == "Experiments and Results" and paragraph.startswith(
                "The threshold analysis"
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
        "https://github.com/<student-username>/mfe411tc-case2-production-cut"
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
