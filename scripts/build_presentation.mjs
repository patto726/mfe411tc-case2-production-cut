import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import {
  Presentation,
  PresentationFile,
} from "@oai/artifact-tool";

const scriptDir = path.dirname(fileURLToPath(import.meta.url));
const workspaceDir =
  process.env.MFE411_WORKSPACE || path.resolve(scriptDir, "../..");
const skillDir = process.env.PRESENTATION_SKILL_DIR;
const runtimePython = process.env.RUNTIME_PYTHON || "python";
if (!skillDir) {
  throw new Error(
    "Set PRESENTATION_SKILL_DIR to the installed presentations skill directory.",
  );
}
const buildDir = path.join(workspaceDir, ".presentation-build");
const outputDir = path.join(workspaceDir, "presentation");
const finalPptx = path.join(
  outputDir,
  "MFE411TC_Case2_Production_Cut_Presentation_Final.pptx",
);
const speakerScriptPath = path.join(outputDir, "speaker_script.md");

const width = 1280;
const height = 720;
const page = { left: 64, top: 58, width: 1152, height: 604 };
const font = "Arial";
const navy = "#17324D";
const blue = "#2F6B9A";
const orange = "#D97706";
const red = "#B42318";
const grey = "#667085";
const pale = "#F5F7FA";
const white = "#FFFFFF";

await fs.mkdir(buildDir, { recursive: true });
await fs.mkdir(outputDir, { recursive: true });

const speakerNotes = [
  "Good afternoon. I chose Case 2, the PFA production cut. My question is whether process variables can predict the binary foreign-material defect and, more importantly, which grinding or airflow signals should trigger engineering action.",
  "The operating problem is a recurrent foreign-material defect at the polariser-attachment step. The case presentation reports a 1.28 percent baseline, an improvement target below 0.8 percent, and a stretch target below 0.6 percent. The user is a process engineer who needs a credible warning before the next defective unit, not a retrospective accuracy score.",
  "I began with the provided CSV: 2,798 rows and 23 inputs. The outcome is binary, with 747 defects and a 26.7 percent positive rate. I found no missing values, but there were 242 exact duplicate rows, one constant column, and three pairs of identical columns. Removing those left 2,556 observations and 19 inputs. I removed exact duplicates before validation because otherwise the same production state could appear in training and testing.",
  "I used four models. A prior-only baseline established the no-information result. Logistic regression provided an interpretable linear reference. Random forest and histogram gradient boosting tested nonlinear thresholds and interactions. I used three validation designs: a stratified holdout for interpolation, ten contiguous production blocks for cross-state testing, and a chronological final-period holdout for a deployment-like stress test. I also used permutation importance and grouped permutation so correlated settings could not be overinterpreted.",
  "The stratified holdout looks almost perfect: gradient boosting reaches ROC-AUC 0.9999 and PR-AUC 0.9998. That result does not survive the final-period holdout. Logistic regression keeps ROC-AUC 0.813, random forest falls to 0.413, and gradient boosting reaches 0.711. The final period defect rate is 69.1 percent, while training prevalence is 16.9 percent, so probability calibration changes. The lesson is that nearby production records are highly separable, but extrapolation is much harder.",
  "Permutation importance is unambiguous. Removing the TFT-B use count lowers PR-AUC by 0.255, and removing CF2-B lowers it by 0.242. The next variable, TFT-A, lowers PR-AUC by only 0.019. When I permute the two B-disc counters together, PR-AUC drops by 0.618. These are the dominant measured predictors and agree with the case hypothesis that disc wear affects the foreign-material condition.",
  "At the operating thresholds, the joint state is highly informative. Neither counter above limit has a 4.5 percent defect rate. CF2-B alone above 50,000 has 18.0 percent. When both are above 50,000 and 60,000, 511 of 559 records are defective: 91.4 percent, with a 95 percent interval from 88.8 to 93.5 percent. But this is a cross-sectional association. The counters also encode production time and maintenance history, so the data do not prove that replacement alone creates the same reduction.",
  "My recommendation is a tiered alert with human confirmation. When either counter approaches its limit, engineering can plan replacement. When both exceed the limits, the process should be inspected immediately. A hard stop remains an equipment-control decision. The next study should record replacement events and evaluate the next production period. In short, joint disc wear is a strong signal, and the validation is strong enough to support monitoring, but not automatic causal claims.",
];

const speakerScriptMarkdown = `# MFE411TC Case 2 presentation script

Target duration: approximately 4 minutes 30 seconds to 5 minutes.

${speakerNotes
  .map(
    (note, index) =>
      `## Slide ${index + 1}\n\n${note}\n`,
  )
  .join("\n")}
`;

await fs.writeFile(speakerScriptPath, speakerScriptMarkdown, "utf8");

function addText(
  slide,
  text,
  position,
  {
    size = 28,
    color = navy,
    bold = false,
    italic = false,
    align = "left",
    valign = "top",
    name = undefined,
  } = {},
) {
  const shape = slide.shapes.add({
    geometry: "textbox",
    name,
    position,
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 },
  });
  shape.text = text;
  shape.text.style = {
    typeface: font,
    fontSize: size,
    color,
    bold,
    italic,
    alignment: align,
    verticalAlignment: valign,
  };
  return shape;
}

function addTitle(slide, text, kicker = undefined) {
  if (kicker) {
    addText(
      slide,
      kicker.toUpperCase(),
      { left: page.left, top: page.top, width: page.width, height: 22 },
      { size: 13, color: blue, bold: true },
    );
  }
  addText(
    slide,
    text,
    {
      left: page.left,
      top: kicker ? page.top + 34 : page.top,
      width: page.width,
      height: 78,
    },
    { size: 38, color: navy, bold: true, name: "slide-title" },
  );
}

function addFooter(slide, index) {
  addText(
    slide,
    `${String(index + 1).padStart(2, "0")} / 08`,
    { left: 1130, top: 678, width: 86, height: 18 },
    { size: 11, color: grey, align: "right" },
  );
  addText(
    slide,
    "MFE411TC  |  Case 2 Production Cut",
    { left: 64, top: 678, width: 520, height: 18 },
    { size: 11, color: grey },
  );
}

function addSource(slide, text) {
  addText(
    slide,
    text,
    { left: 64, top: 642, width: 1040, height: 18 },
    { size: 10, color: grey },
  );
}

function newContentSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = pale;
  return slide;
}

function formatChart(chart, { numberFormat = "0.0", yMax = 1 } = {}) {
  chart.titleTextStyle.typeface = font;
  chart.titleTextStyle.fontSize = 16;
  chart.titleTextStyle.bold = true;
  chart.titleTextStyle.fill = navy;
  chart.xAxis.textStyle.typeface = font;
  chart.xAxis.textStyle.fontSize = 12;
  chart.xAxis.textStyle.fill = grey;
  chart.xAxis.line.style = "solid";
  chart.xAxis.line.fill = "#D0D5DD";
  chart.xAxis.line.width = 1;
  chart.xAxis.majorGridlines = null;
  chart.yAxis.numberFormatCode = numberFormat;
  chart.yAxis.min = 0;
  chart.yAxis.max = yMax;
  chart.yAxis.textStyle.typeface = font;
  chart.yAxis.textStyle.fontSize = 12;
  chart.yAxis.textStyle.fill = grey;
  chart.yAxis.line.style = "solid";
  chart.yAxis.line.fill = "#D0D5DD";
  chart.yAxis.line.width = 1;
  chart.yAxis.majorGridlines.style = "solid";
  chart.yAxis.majorGridlines.fill = "#E4E7EC";
  chart.yAxis.majorGridlines.width = 1;
  chart.legend.position = "bottom";
  chart.legend.overlay = false;
  chart.legend.textStyle.typeface = font;
  chart.legend.textStyle.fontSize = 12;
  chart.legend.textStyle.fill = grey;
}

const presentation = Presentation.create({
  slideSize: { width, height },
});

// Slide 1: minimal title slide.
{
  const slide = presentation.slides.add();
  slide.background.fill = navy;
  addText(
    slide,
    "MFE411TC  |  CASE 2",
    { left: 76, top: 68, width: 520, height: 28 },
    { size: 16, color: "#A9C4D8", bold: true },
  );
  addText(
    slide,
    "Grinding-Disc Wear and PFA Foreign-Material Defects",
    { left: 76, top: 158, width: 980, height: 196 },
    { size: 48, color: white, bold: true, name: "cover-title" },
  );
  addText(
    slide,
    "A predictive and validation study of production process signals",
    { left: 76, top: 374, width: 850, height: 64 },
    { size: 24, color: "#DCE6EE" },
  );
  addText(
    slide,
    "[Student Name]  |  2026-27 Semester 1",
    { left: 76, top: 608, width: 700, height: 28 },
    { size: 15, color: "#DCE6EE" },
  );
  slide.speakerNotes.text = speakerNotes[0];
}

// Slide 2: problem and intended decision.
{
  const slide = newContentSlide();
  addTitle(slide, "A recurrent defect needs an earlier operating signal");
  addText(
    slide,
    "The binary outcome records whether a PFA foreign-material defect occurred in the polariser-attachment step.",
    { left: 64, top: 176, width: 650, height: 98 },
    { size: 25, color: navy },
  );
  addText(
    slide,
    "The intended user is a process or equipment engineer deciding whether to inspect, clean, or replace a grinding disc.",
    { left: 64, top: 306, width: 650, height: 112 },
    { size: 23, color: grey },
  );
  addText(
    slide,
    "The target is a measurable warning signal, not a retrospective model score.",
    { left: 64, top: 468, width: 650, height: 74 },
    { size: 24, color: red, bold: true },
  );
  addText(
    slide,
    "1.28%",
    { left: 790, top: 182, width: 360, height: 72 },
    { size: 54, color: navy, bold: true, align: "right" },
  );
  addText(
    slide,
    "four-month baseline",
    { left: 790, top: 252, width: 360, height: 28 },
    { size: 15, color: grey, align: "right" },
  );
  addText(
    slide,
    "<0.8%",
    { left: 790, top: 330, width: 360, height: 72 },
    { size: 54, color: orange, bold: true, align: "right" },
  );
  addText(
    slide,
    "improvement target",
    { left: 790, top: 400, width: 360, height: 28 },
    { size: 15, color: grey, align: "right" },
  );
  addText(
    slide,
    "<0.6%",
    { left: 790, top: 478, width: 360, height: 72 },
    { size: 54, color: blue, bold: true, align: "right" },
  );
  addText(
    slide,
    "stretch target",
    { left: 790, top: 548, width: 360, height: 28 },
    { size: 15, color: grey, align: "right" },
  );
  addSource(
    slide,
    "Source: MFE411TC Case 2 presentation, PFA Y-yx analysis.",
  );
  addFooter(slide, 1);
  slide.speakerNotes.text = speakerNotes[1];
}

// Slide 3: data audit table.
{
  const slide = newContentSlide();
  addTitle(slide, "De-duplication leaves 2,556 analysable production records", "Data audit");
  addText(
    slide,
    "23 process inputs",
    { left: 64, top: 184, width: 300, height: 44 },
    { size: 26, color: navy, bold: true },
  );
  addText(
    slide,
    "Covers grinding, pressure, airflow, knife settings and disc use.",
    { left: 64, top: 234, width: 330, height: 96 },
    { size: 18, color: grey },
  );
  addText(
    slide,
    "26.7% defective",
    { left: 64, top: 352, width: 300, height: 44 },
    { size: 26, color: red, bold: true },
  );
  addText(
    slide,
    "Y is binary. Accuracy alone is misleading.",
    { left: 64, top: 402, width: 330, height: 70 },
    { size: 18, color: grey },
  );
  const table = slide.tables.add({
    rows: 6,
    columns: 2,
    left: 486,
    top: 174,
    width: 720,
    height: 390,
    columnTracks: [
      { mode: "fr", value: 1.45 },
      { mode: "fr", value: 1 },
    ],
    values: [
      ["Audit item", "Result"],
      ["Raw observations", "2,798"],
      ["Exact duplicate rows", "242 (8.7%)"],
      ["Constant / identical columns", "1 / 3"],
      ["Modelling rows", "2,556"],
      ["Defect records", "699 (27.3%)"],
    ],
  });
  table.styleOptions = { headerRow: true, bandedRows: true };
  table.rows[0].height = 56;
  for (let row = 1; row < 6; row += 1) table.rows[row].height = 62;
  const headerCells = table.cells.block({
    row: 0,
    column: 0,
    rowCount: 1,
    columnCount: 2,
  });
  headerCells.fill = navy;
  headerCells.textStyle.typeface = font;
  headerCells.textStyle.fontSize = 18;
  headerCells.textStyle.bold = true;
  headerCells.textStyle.color = white;
  const bodyCells = table.cells.block({
    row: 1,
    column: 0,
    rowCount: 5,
    columnCount: 2,
  });
  bodyCells.textStyle.typeface = font;
  bodyCells.textStyle.fontSize = 18;
  bodyCells.textStyle.color = navy;
  const resultCells = table.cells.block({
    row: 1,
    column: 1,
    rowCount: 5,
    columnCount: 1,
  });
  resultCells.textStyle.typeface = font;
  resultCells.textStyle.fontSize = 19;
  resultCells.textStyle.bold = true;
  resultCells.textStyle.color = red;
  for (let row = 0; row < 6; row += 1) {
    for (let column = 0; column < 2; column += 1) {
      const cell = table.getCell(row, column);
      cell.text.typeface = font;
      cell.text.fontSize = row === 0 ? 18 : column === 1 ? 19 : 18;
      cell.text.bold = row === 0 || column === 1;
      cell.text.color = row === 0 ? white : column === 1 ? red : navy;
    }
  }
  table.borders.assign({ style: "solid", fill: "#D0D5DD", width: 1 });
  addSource(slide, "Source: supplied Cut.csv; calculations by author.");
  addFooter(slide, 2);
  slide.speakerNotes.text = speakerNotes[2];
}

// Slide 4: validation design.
{
  const slide = newContentSlide();
  addTitle(slide, "Three validation questions prevent a misleading headline");
  const columns = [
    {
      x: 64,
      number: "01",
      title: "Prepare",
      body: "Remove exact duplicate rows, constants and redundant process columns. Keep raw settings and record the audit.",
    },
    {
      x: 442,
      number: "02",
      title: "Compare",
      body: "Prior baseline, logistic regression, random forest and histogram gradient boosting.",
    },
    {
      x: 820,
      number: "03",
      title: "Stress-test",
      body: "Stratified holdout, ten production blocks and a chronological final-period holdout.",
    },
  ];
  for (const item of columns) {
    addText(
      slide,
      item.number,
      { left: item.x, top: 178, width: 80, height: 48 },
      { size: 35, color: orange, bold: true },
    );
    addText(
      slide,
      item.title,
      { left: item.x, top: 246, width: 300, height: 44 },
      { size: 27, color: navy, bold: true },
    );
    addText(
      slide,
      item.body,
      { left: item.x, top: 316, width: 306, height: 206 },
      { size: 20, color: grey },
    );
  }
  addText(
    slide,
    "Primary metrics: ROC-AUC, PR-AUC, F1, precision, recall and Brier score.",
    { left: 64, top: 582, width: 1040, height: 38 },
    { size: 20, color: red, bold: true },
  );
  addSource(slide, "Method implementation: scikit-learn; validation design by author.");
  addFooter(slide, 3);
  slide.speakerNotes.text = speakerNotes[3];
}

// Slide 5: performance chart.
{
  const slide = newContentSlide();
  addTitle(slide, "Random holdout overstates final-period performance");
  const chart = slide.charts.add("bar", {
    position: { left: 64, top: 168, width: 770, height: 440 },
    title: "ROC-AUC by model and validation design",
    titlePlacement: "aboveChart",
    categories: ["Logistic", "Random forest", "Gradient boosting"],
    series: [
      {
        name: "Stratified ROC-AUC",
        values: [0.958, 0.9999, 0.9999],
        fill: blue,
      },
      {
        name: "Temporal ROC-AUC",
        values: [0.8128, 0.4126, 0.7113],
        fill: orange,
      },
    ],
    hasLegend: true,
    barOptions: { direction: "column", grouping: "clustered", gapWidth: 52 },
    dataLabels: {
      showValue: true,
      position: "outEnd",
      numberFormatCode: "0.00",
      textStyle: { typeface: font, fontSize: 10, fill: navy },
    },
  });
  formatChart(chart, { yMax: 1.08 });
  addText(
    slide,
    "PR-AUC",
    { left: 874, top: 174, width: 330, height: 32 },
    { size: 17, color: blue, bold: true },
  );
  addText(
    slide,
    "Logistic 0.914 → 0.889\nRandom forest 0.9997 → 0.714\nGradient boosting 0.9998 → 0.867",
    { left: 874, top: 214, width: 330, height: 160 },
    { size: 19, color: navy },
  );
  addText(
    slide,
    "Final-period prevalence rises from 16.9% to 69.1%. Calibration and threshold transfer fail even when ranking improves.",
    { left: 874, top: 396, width: 330, height: 142 },
    { size: 19, color: grey },
  );
  addSource(slide, "Source: author's calculations from the supplied Cut.csv.");
  addFooter(slide, 4);
  slide.speakerNotes.text = speakerNotes[4];
}

// Slide 6: importance chart.
{
  const slide = newContentSlide();
  addTitle(slide, "The two current B-disc counters dominate prediction");
  const chart = slide.charts.add("bar", {
    position: { left: 64, top: 160, width: 790, height: 458 },
    title: "Permutation importance (PR-AUC drop)",
    titlePlacement: "aboveChart",
    categories: [
      "Inlet wind pressure",
      "Downwind knife 4",
      "CF2-A use count",
      "TFT length compensation",
      "CF2 press-in volume",
      "TFT-A use count",
      "CF2-B use count",
      "TFT-B use count",
    ],
    series: [
      {
        name: "PR-AUC drop",
        values: [0.0001, 0.0003, 0.0007, 0.001, 0.0105, 0.0189, 0.2421, 0.2549],
        fill: red,
      },
    ],
    hasLegend: false,
    barOptions: { direction: "bar", grouping: "clustered", gapWidth: 42 },
    dataLabels: {
      showValue: true,
      position: "outEnd",
      numberFormatCode: "0.000",
      textStyle: { typeface: font, fontSize: 10, fill: navy },
    },
  });
  formatChart(chart, { numberFormat: "0.00", yMax: 0.29 });
  chart.xAxis.max = 0.29;
  addText(
    slide,
    "0.618",
    { left: 892, top: 190, width: 300, height: 72 },
    { size: 54, color: red, bold: true },
  );
  addText(
    slide,
    "PR-AUC drop when the current B-disc pair is permuted together",
    { left: 892, top: 258, width: 300, height: 92 },
    { size: 20, color: navy },
  );
  addText(
    slide,
    "TFT-B alone: 0.255\nCF2-B alone: 0.242\nAll other inputs: ≤0.019",
    { left: 892, top: 388, width: 300, height: 140 },
    { size: 21, color: grey },
  );
  addSource(slide, "Source: author's permutation analysis of Cut.csv.");
  addFooter(slide, 5);
  slide.speakerNotes.text = speakerNotes[5];
}

// Slide 7: risk groups.
{
  const slide = newContentSlide();
  addTitle(slide, "Both counters above limit has a 91.4% observed defect rate");
  const chart = slide.charts.add("bar", {
    position: { left: 64, top: 170, width: 760, height: 430 },
    title: "Defect rate by counter threshold group",
    titlePlacement: "aboveChart",
    categories: ["Neither", "TFT-B only", "CF2-B only", "Both"],
    series: [
      {
        name: "Defect rate",
        values: [0.045, 0.0, 0.1796, 0.9141],
        fill: red,
        points: [
          { idx: 0, fill: "#9DB3C7" },
          { idx: 1, fill: "#D8C39B" },
          { idx: 2, fill: "#E6975B" },
        ],
      },
    ],
    hasLegend: false,
    barOptions: { direction: "column", grouping: "clustered", gapWidth: 48 },
    dataLabels: {
      showValue: true,
      position: "outEnd",
      numberFormatCode: "0.0%",
      textStyle: { typeface: font, fontSize: 13, bold: true, fill: navy },
    },
  });
  formatChart(chart, { numberFormat: "0%", yMax: 1.08 });
  addText(
    slide,
    "511 / 559",
    { left: 864, top: 188, width: 330, height: 72 },
    { size: 48, color: red, bold: true },
  );
  addText(
    slide,
    "defects when CF2-B > 50,000 and TFT-B > 60,000",
    { left: 864, top: 258, width: 330, height: 86 },
    { size: 21, color: navy },
  );
  addText(
    slide,
    "Precision 91.4%\nRecall 73.1%",
    { left: 864, top: 378, width: 330, height: 98 },
    { size: 25, color: navy, bold: true },
  );
  addText(
    slide,
    "Strong joint risk signal; causal effect remains unverified.",
    { left: 864, top: 510, width: 330, height: 70 },
    { size: 19, color: grey },
  );
  addSource(slide, "Source: author's threshold analysis of Cut.csv.");
  addFooter(slide, 6);
  slide.speakerNotes.text = speakerNotes[6];
}

// Slide 8: recommendation.
{
  const slide = newContentSlide();
  addTitle(slide, "A tiered alert is supported; automated shutdown is not");
  const rows = [
    {
      y: 174,
      label: "MONITOR",
      text: "Either counter approaches its limit: plan replacement and review equipment condition.",
      color: blue,
    },
    {
      y: 308,
      label: "WARN",
      text: "Both counters exceed limits: inspect immediately and escalate within the approved process.",
      color: orange,
    },
    {
      y: 442,
      label: "CONTROL",
      text: "Keep hard stops under engineering authority until prospective validation confirms benefit.",
      color: red,
    },
  ];
  for (const row of rows) {
    addText(
      slide,
      row.label,
      { left: 64, top: row.y, width: 150, height: 28 },
      { size: 15, color: row.color, bold: true },
    );
    addText(
      slide,
      row.text,
      { left: 230, top: row.y - 10, width: 930, height: 84 },
      { size: 23, color: navy },
    );
  }
  addText(
    slide,
    "Next study: record every replacement event, recalibrate on the next period, and compare defect rates before and after intervention.",
    { left: 64, top: 586, width: 1090, height: 58 },
    { size: 19, color: grey, italic: true },
  );
  addSource(slide, "Source: author's analysis; AI-use declaration provided in the report.");
  addFooter(slide, 7);
  slide.speakerNotes.text = speakerNotes[7];
}

const requirements = {
  explicitTotalSlideCount: 8,
  requiredNativeTableOwnerSlides: [3],
  requiredNativeChartOwnerSlides: [5, 6, 7],
  materializeLiteralChartWorkbooks: true,
};

const candidatePath = path.join(buildDir, "candidate.pptx");
const candidate = await PresentationFile.exportPptx(presentation);
await candidate.save(candidatePath);

const { finalizePresentation } = await import(
  pathToFileURL(
    path.join(skillDir, "container_tools/artifact_tool_utils.mjs"),
  ).href
);

const receiptPath = path.join(buildDir, "presentation.validation.json");
const result = await finalizePresentation({
  ...requirements,
  workspaceDir,
  candidatePath,
  finalPath: finalPptx,
  pythonExecutable: runtimePython,
  integrityValidatorPath: path.join(
    skillDir,
    "container_tools/inspect_presentation_package_integrity.py",
  ),
  layoutValidatorPath: path.join(
    skillDir,
    "container_tools/inspect_presentation_layout_geometry.py",
  ),
  layoutArgs: [
    "--expected-slide-size-emu",
    "12192000,6858000",
    "--validate-bullet-geometry",
    "--validate-heading-fit",
    "--require-native-table-slide",
    "3",
  ],
  fontPolicy: { basis: "design", families: [font] },
  verifyArtifactToolImport: true,
  receiptPath,
});

console.log(JSON.stringify(result, null, 2));
