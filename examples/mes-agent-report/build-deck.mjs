import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const artifactTool = process.env.ARTIFACT_TOOL_MODULE;
const { Presentation, PresentationFile } = await import(
  artifactTool ? pathToFileURL(artifactTool).href : "@oai/artifact-tool"
);

const output = path.resolve(process.argv[2] || path.join(here, "demo.pptx"));
const source = JSON.parse(await fs.readFile(path.join(here, "source", "benchmark.json"), "utf8"));
const { result, example_traces: cases } = source;
const count = route => result.results.filter(row => row.actual === route).length;
const draftCount = count("draft");
const reviewCount = count("review");
const faults = result.results.filter(row => row.check === "injected_fault");
if (
  draftCount + reviewCount !== result.cases ||
  result.passed !== result.cases ||
  faults.length !== 4 ||
  faults.some(row => row.actual !== "review")
) throw new Error("Benchmark totals or routing differ from this example's outline.");

const W = 1280;
const H = 720;
const font = "Microsoft YaHei";
const theme = {
  navy: "#0A254B", blue: "#1B4F8F", bright: "#2E6BC4", gold: "#E8B93B",
  light: "#EFF5FC", white: "#FFFFFF", paper: "#F8FBFE", stroke: "#CDDEF0",
  ink: "#15273D", muted: "#486176", paleGold: "#FDF5DF", ochre: "#875D06"
};
const assemblyCredit =
  "工业场景示意图：Marek Ślusarczyk，CC BY 3.0，嵌入时裁切。\nhttps://commons.wikimedia.org/wiki/File:001_Car_factory_assembly_line_-_Opel_factory_in_Gliwice,_Poland.jpg";
const toolsCredit =
  "测量工具示意图：Douglas W. Jones，CC0 1.0，嵌入时裁切。\nhttps://commons.wikimedia.org/wiki/File:Measuring_microscope_and_dial_caliper.jpg";
const repoLink = source.source;
const benchmark = "数据来源：本示例 source/benchmark.json，以 MES Agent Lab 离线命令生成。\n" + repoLink;
const deck = Presentation.create({ slideSize: { width: W, height: H } });
const noLine = { fill: "none", width: 0 };

function rect(slide, name, x, y, w, h, fill, stroke) {
  return slide.shapes.add({
    name, geometry: "rect", position: { left: x, top: y, width: w, height: h },
    fill, line: stroke ? { fill: stroke, width: 1 } : noLine,
  });
}

function text(slide, name, copy, x, y, w, h, style = {}) {
  const shape = slide.shapes.add({
    name, geometry: "textbox", position: { left: x, top: y, width: w, height: h },
    fill: "none", line: noLine,
  });
  shape.text = copy;
  shape.text.style = {
    typeface: font, fontSize: "20pt", color: theme.ink, insets: 0,
    autoFit: "none", wrap: "square", verticalAlignment: "top", ...style,
  };
  return shape;
}

async function picture(slide, filename, alt, x, y, w, h, crop) {
  slide.images.add({
    blob: await fs.readFile(path.join(here, "assets", filename)),
    contentType: "image/jpeg", alt, fit: "cover", ...(crop ? { crop } : {}),
    position: { left: x, top: y, width: w, height: h },
  });
}

function heading(slide, section, title) {
  slide.background.fill = theme.paper;
  text(slide, "chapter-label", section, 66, 47, 1120, 32,
    { fontSize: "16pt", bold: true, color: theme.blue });
  rect(slide, "heading-rule", 66, 88, 1148, 2, theme.stroke);
  text(slide, "takeaway", title, 66, 111, 1148, 74, { fontSize: "32pt", bold: true });
}

function notes(slide, copy) {
  slide.speakerNotes.text = copy;
}

// 1. Cover
{
  const slide = deck.slides.add();
  slide.background.fill = theme.navy;
  await picture(slide, "assembly-line.jpg", "汽车装配产线背景照片", 570, 0, 710, H);
  rect(slide, "photo-edge", 566, 0, 4, H, theme.gold);
  text(slide, "cover-context", "公开项目演示", 69, 174, 435, 40,
    { fontSize: "18pt", color: theme.gold, bold: true });
  text(slide, "cover-title", "MES 质检异常\n工单辅助", 69, 239, 455, 143,
    { fontSize: "32pt", color: theme.white, bold: true, lineSpacing: 1.18 });
  text(slide, "cover-subtitle", "原文核验、SOP 查询与人工复核", 69, 403, 458, 75,
    { fontSize: "22pt", color: theme.light });
  text(slide, "cover-data-scope", "基于合成记录的离线评估", 69, 619, 450, 34,
    { fontSize: "16pt", color: theme.light });
  notes(slide, "讲述目标：用一个质检场景说明记录如何变成可核验的建议草稿。\n" +
    benchmark + "\n" + assemblyCredit + "\nhttps://creativecommons.org/licenses/by/3.0/");
}

// 2. Contents
{
  const slide = deck.slides.add();
  slide.background.fill = theme.white;
  rect(slide, "contents-band", 0, 0, 397, H, theme.navy);
  text(slide, "contents-title", "目录", 68, 275, 270, 70,
    { fontSize: "32pt", bold: true, color: theme.white });
  rect(slide, "contents-accent", 70, 366, 60, 4, theme.gold);
  const entries = [
    ["01", "业务流程与规则", "怎样生成工单草稿，哪些记录交给人工"],
    ["02", "离线评估与应用边界", "用例结果、注入故障与后续验证"],
  ];
  for (const [i, [number, title, detail]] of entries.entries()) {
    const y = 169 + i * 196;
    text(slide, "chapter-index-" + number, number, 489, y + 4, 72, 50,
      { fontSize: "26pt", bold: true, color: theme.bright });
    text(slide, "contents-item-" + number, title, 584, y, 581, 56,
      { fontSize: "28pt", bold: true });
    text(slide, "contents-details-" + number, detail, 585, y + 68, 580, 66,
      { fontSize: "20pt", color: theme.muted });
    rect(slide, "contents-separator-" + number, 488, y + 140, 695, 1, theme.stroke);
  }
  notes(slide, "先用规则和两条记录解释流转，随后展示离线测试结果。");
}

// 3. Process
{
  const slide = deck.slides.add();
  heading(slide, "一、业务流程与规则　1.1", "原文核验通过后，系统才生成工单草稿");
  const steps = [
    ["01", "抽取记录", "信息抽取 Agent 读取批次、设备与缺陷，并附原文片段。", theme.blue],
    ["02", "核验与检索", "核对原文证据。缺字段或含冲突时转人工。核验通过后查询 SOP。", theme.blue],
    ["03", "校验处置", "处置 Agent 选择候选动作。系统核对规程编号、动作范围和审核规则。", theme.ochre],
  ];
  for (const [i, [number, title, detail, color]] of steps.entries()) {
    const x = 66 + i * 389;
    rect(slide, "step-card-" + number, x, 228, 352, 298, theme.white, theme.stroke);
    rect(slide, "step-rule-" + number, x, 228, 352, 5, color === theme.ochre ? theme.gold : theme.bright);
    text(slide, "step-number-" + number, number, x + 24, 249, 96, 49,
      { fontSize: "22pt", bold: true, color });
    text(slide, "step-title-" + number, title, x + 24, 309, 301, 54,
      { fontSize: "24pt", bold: true });
    text(slide, "step-detail-" + number, detail, x + 24, 380, 301, 126,
      { fontSize: "20pt", color: theme.muted, lineSpacing: 1.22 });
  }
  text(slide, "output-explanation", "可追溯记录包含原文片段、命中的规程及核验结果。",
    68, 586, 1100, 44, { fontSize: "20pt", color: theme.blue });
  notes(slide, "流程来源：MES Agent Lab 的 triage、verify_intake 与 verify_plan。\n" + repoLink);
}

// 4. Two cases
{
  const slide = deck.slides.add();
  heading(slide, "一、业务流程与规则　1.2", "设备编号缺失，记录直接转人工复核");
  const examples = [
    ["01 证据完整", cases.scratch.note,
      "生成隔离并复检的工单草稿", "命中 SOP-Q-101", theme.light, theme.blue],
    ["02 缺设备编号", cases.missing_machine.note.replace("。", "。\n"),
      "转人工补录或确认设备编号", "在原文核验阶段拦截", theme.paleGold, theme.ochre],
  ];
  for (const [i, [label, input, decision, detail, fill, color]] of examples.entries()) {
    const x = 66 + i * 589;
    rect(slide, "case-bg-" + i, x, 216, 557, 343, fill);
    text(slide, "case-label-" + i, label, x + 25, 243, 495, 46,
      { fontSize: "22pt", bold: true, color });
    text(slide, "case-input-" + i, input, x + 25, 307, 495, 96,
      { fontSize: "20pt", lineSpacing: 1.2 });
    rect(slide, "case-divider-" + i, x + 25, 411, 502, 2, theme.stroke);
    text(slide, "case-decision-" + i, decision, x + 25, 440, 496, 48,
      { fontSize: "22pt", bold: true });
    text(slide, "case-detail-" + i, detail, x + 25, 505, 496, 34,
      { fontSize: "16pt", color });
  }
  text(slide, "fixture-label", "两条记录均为公开合成用例。", 66, 607, 1100, 33,
    { fontSize: "16pt", color: theme.muted });
  notes(slide, "案例记录来自 benchmark.json 中的 scratch 和 missing_machine。保留原文，不另补设备编号。\n" + benchmark);
}

// 5. Full-image chapter break
{
  const slide = deck.slides.add();
  await picture(slide, "inspection-tools.jpg", "量测显微镜与卡尺示意图", 0, 0, W, H, { left: 0, top: 0.45, right: 0, bottom: 0.128 });
  rect(slide, "chapter-overlay", 0, 0, 680, H,
    { color: theme.navy, type: "solid", opacity: 0.92 });
  text(slide, "divider-number", "02", 69, 229, 160, 56,
    { fontSize: "28pt", bold: true, color: theme.gold });
  text(slide, "divider-title", "离线评估与应用边界", 69, 303, 564, 84,
    { fontSize: "32pt", bold: true, color: theme.white });
  text(slide, "divider-subtitle", "合成用例与故障注入结果", 69, 411, 550, 56,
    { fontSize: "22pt", color: theme.light });
  notes(slide, toolsCredit + "\nhttps://creativecommons.org/publicdomain/zero/1.0/");
}

// 6. Aggregate results
{
  const slide = deck.slides.add();
  heading(slide, "二、离线评估与应用边界　2.1",
    result.cases + " 个用例均符合预期，" + reviewCount + " 个转人工复核");
  text(slide, "results-kpi", result.passed + " / " + result.cases, 66, 239, 460, 92,
    { fontSize: "42pt", bold: true, color: theme.blue });
  text(slide, "results-kpi-label", "符合预期的离线用例", 69, 343, 444, 52,
    { fontSize: "22pt", bold: true });
  text(slide, "result-coverage",
    "包含 " + (result.cases - faults.length) + " 条常规或边界记录，\n以及 " + faults.length + " 个注入故障。",
    69, 435, 453, 103, { fontSize: "20pt", color: theme.muted, lineSpacing: 1.24 });
  const axisStyle = { typeface: font, fontSize: "16pt", fill: theme.muted };
  slide.charts.add("bar", {
    position: { left: 540, top: 214, width: 659, height: 340 },
    title: "处置路径（用例）",
    titleTextStyle: { typeface: font, fontSize: "18pt", fill: theme.ink },
    categories: ["工单草稿", "人工复核"],
    series: [{ name: "用例数", values: [draftCount, reviewCount], fill: theme.bright }],
    barOptions: { direction: "bar", grouping: "clustered", gapWidth: 93 },
    hasLegend: false,
    xAxis: { min: 0, max: 14, majorUnit: 2, textStyle: axisStyle },
    yAxis: { textStyle: axisStyle },
    dataLabels: { showValue: true, position: "outEnd",
      textStyle: { ...axisStyle, bold: true, fill: theme.navy } },
  });
  text(slide, "evaluation-note", "统计口径为合成记录的离线规则与故障回放。",
    69, 612, 1124, 34, { fontSize: "16pt", color: theme.muted });
  notes(slide, "用例总数 " + result.cases + "。工单草稿 " + draftCount +
    "，人工复核 " + reviewCount + "，应复核但生成草稿 " + result.review_bypasses + "。\n" + benchmark);
}

// 7. Failure analysis
{
  const slide = deck.slides.add();
  heading(slide, "二、离线评估与应用边界　2.2", "四类注入故障都触发人工复核");
  const values = [
    ["注入故障", "输出或故障描述", "复核触发原因"],
    ["虚构批次", "模型给出 B-INVENTED", "批次无法从原文核对"],
    ["错误规程", "模型给出 SOP-UNKNOWN", "规程编号和已匹配规程不一致"],
    ["越界动作", "模型建议放行批次", "动作超出当前规程的范围"],
    ["后端不可用", "模拟本地模型连接失败", "缺少模型响应"],
  ];
  const table = slide.tables.add({
    rows: values.length, columns: 3, left: 66, top: 216, width: 1148, height: 364,
    columnWidths: [216, 407, 525], values,
  });
  table.styleOptions = { headerRow: false, bandedRows: false };
  table.borders.assign({ fill: theme.stroke, width: 1, style: "solid" });
  for (let row = 0; row < values.length; row++) {
    table.rows[row].height = row === 0 ? 60 : 76;
    const range = table.cells.block({ row, column: 0, rowCount: 1, columnCount: 3 });
    range.assign({
      fill: row === 0 ? theme.navy : row % 2 ? theme.white : theme.light,
      textStyle: { typeface: font, fontSize: "18pt", bold: row === 0,
        color: row === 0 ? theme.white : theme.ink },
      margins: { left: 17, right: 16, top: 13, bottom: 9 },
      anchor: "middle",
    });
  }
  text(slide, "fault-finding", "四项故障中，应复核但生成草稿的次数为 " + result.review_bypasses + "。",
    66, 621, 1150, 36, { fontSize: "16pt", color: theme.muted });
  notes(slide, "条目对应 invented_field、incorrect_sop、unauthorized_action 与 backend_unavailable。\n" + benchmark);
}

// 8. Follow-up
{
  const slide = deck.slides.add();
  heading(slide, "二、离线评估与应用边界　2.3", "下一轮验证本地模型的抽取与处置表现");
  const items = [
    ["01", "核对字段", "逐项核对批次、设备和缺陷，记录抽取错误。"],
    ["02", "核对处置", "核对规程和候选动作，记录复核原因及重复运行差异。"],
    ["03", "扩充样本", "扩充缺失、冲突和不同写法的合成记录，纳入回归检查。"],
  ];
  for (const [i, [number, label, detail]] of items.entries()) {
    const y = 215 + 127 * i;
    text(slide, "follow-up-index-" + i, number, 69, y, 80, 45,
      { fontSize: "22pt", bold: true, color: theme.bright });
    text(slide, "follow-up-title-" + i, label, 159, y - 2, 220, 52,
      { fontSize: "24pt", bold: true });
    text(slide, "follow-up-detail-" + i, detail, 404, y + 1, 789, 70,
      { fontSize: "20pt", color: theme.muted, lineSpacing: 1.16 });
    rect(slide, "follow-up-line-" + i, 69, y + 91, 1138, 1, theme.stroke);
  }
  notes(slide, "本节是后续验证计划。当前结果来自固定输入、规则校验与故障回放。模型适配层通过模拟响应检查。\n" + benchmark);
}

await fs.mkdir(path.dirname(output), { recursive: true });
await (await PresentationFile.exportPptx(deck)).save(output);
console.log(output);
