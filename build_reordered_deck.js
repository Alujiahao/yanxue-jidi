const pptxgen = require("pptxgenjs");

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "Codex";
pptx.subject = "按PDF框架重排设计";
pptx.title = "齐齐哈尔市人工智能+科技教育综合实训研学基地项目方案";
pptx.company = "Codex";
pptx.lang = "zh-CN";
pptx.theme = {
  headFontFace: "Microsoft YaHei",
  bodyFontFace: "Microsoft YaHei",
  lang: "zh-CN"
};
pptx.defineLayout({ name: "LAYOUT_WIDE", width: 13.333, height: 7.5 });

const W = 13.333;
const H = 7.5;
const C = {
  ink: "15202B",
  muted: "64748B",
  line: "D9E2EA",
  bg: "F7FAFC",
  panel: "FFFFFF",
  teal: "0C8F8B",
  teal2: "DFF5F1",
  orange: "F59E0B",
  orange2: "FFF2CC",
  blue: "2563EB",
  blue2: "E7F0FF",
  green: "16A34A",
  red: "DC2626",
  slate: "334155"
};

function addBg(slide, section = "PROJECT PLAN") {
  slide.background = { color: C.bg };
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: C.bg }, line: { color: C.bg } });
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 0.16, h: H, fill: { color: C.teal }, line: { color: C.teal } });
  slide.addText(section, { x: 0.45, y: 0.22, w: 2.6, h: 0.22, fontSize: 7.5, color: C.teal, bold: true, charSpace: 1 });
}

function title(slide, t, sub) {
  slide.addText(t, { x: 0.48, y: 0.52, w: 8.9, h: 0.44, fontSize: 22, bold: true, color: C.ink, margin: 0 });
  if (sub) slide.addText(sub, { x: 0.5, y: 1.0, w: 10.8, h: 0.3, fontSize: 9.5, color: C.muted, margin: 0 });
}

function footer(slide, page) {
  slide.addText(String(page).padStart(2, "0"), { x: 12.45, y: 7.05, w: 0.42, h: 0.18, fontSize: 8, color: C.muted, align: "right", margin: 0 });
  slide.addShape(pptx.ShapeType.line, { x: 10.7, y: 7.14, w: 1.55, h: 0, line: { color: C.line, width: 0.7 } });
}

function bullet(slide, items, x, y, w, opt = {}) {
  const runs = [];
  items.forEach((it, idx) => {
    runs.push({ text: it, options: { bullet: { type: "ul" }, breakLine: idx !== items.length - 1 } });
  });
  slide.addText(runs, {
    x, y, w, h: opt.h || 2.2, fontSize: opt.size || 10.5, color: opt.color || C.ink,
    breakLine: false, fit: "shrink", valign: "mid", paraSpaceAfterPt: 6, margin: 0.08
  });
}

function card(slide, x, y, w, h, head, body, accent = C.teal) {
  slide.addShape(pptx.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.06, fill: { color: C.panel }, line: { color: C.line, width: 0.8 } });
  slide.addShape(pptx.ShapeType.rect, { x, y, w: 0.08, h, fill: { color: accent }, line: { color: accent } });
  slide.addText(head, { x: x + 0.22, y: y + 0.18, w: w - 0.38, h: 0.24, fontSize: 12.5, bold: true, color: C.ink, margin: 0 });
  slide.addText(body, { x: x + 0.22, y: y + 0.58, w: w - 0.36, h: h - 0.72, fontSize: 9, color: C.slate, fit: "shrink", breakLine: false, margin: 0 });
}

function metric(slide, x, y, w, label, value, note, color = C.teal) {
  slide.addShape(pptx.ShapeType.roundRect, { x, y, w, h: 1.15, rectRadius: 0.06, fill: { color: C.panel }, line: { color: C.line, width: 0.8 } });
  slide.addText(label, { x: x + 0.16, y: y + 0.15, w: w - 0.3, h: 0.22, fontSize: 8.5, color: C.muted, bold: true, margin: 0 });
  slide.addText(value, { x: x + 0.16, y: y + 0.42, w: w - 0.3, h: 0.34, fontSize: 18, color, bold: true, margin: 0, fit: "shrink" });
  slide.addText(note, { x: x + 0.16, y: y + 0.83, w: w - 0.3, h: 0.18, fontSize: 7.5, color: C.muted, margin: 0, fit: "shrink" });
}

function sectionSlide(num, cn, en, items, page) {
  const s = pptx.addSlide();
  s.background = { color: "0E1726" };
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: "0E1726" }, line: { color: "0E1726" } });
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: 0.16, fill: { color: C.orange }, line: { color: C.orange } });
  s.addText(num, { x: 0.7, y: 1.65, w: 1.6, h: 0.7, fontSize: 42, color: C.orange, bold: true, margin: 0 });
  s.addText(cn, { x: 2.05, y: 1.78, w: 5.1, h: 0.56, fontSize: 26, color: "FFFFFF", bold: true, margin: 0 });
  s.addText(en, { x: 2.08, y: 2.42, w: 5.5, h: 0.28, fontSize: 9, color: "B7C7D8", charSpace: 1.1, margin: 0 });
  items.forEach((it, i) => {
    s.addText(it, { x: 2.1 + i * 2.45, y: 4.12, w: 1.85, h: 0.5, fontSize: 13, color: "FFFFFF", bold: true, align: "center", margin: 0 });
    s.addShape(pptx.ShapeType.line, { x: 2.35 + i * 2.45, y: 4.82, w: 1.35, h: 0, line: { color: i % 2 ? C.teal : C.orange, width: 2 } });
  });
  footer(s, page);
}

function simpleTable(slide, x, y, cols, rows, widths, opts = {}) {
  const table = [cols.map(c => ({ text: c, options: { bold: true, color: "FFFFFF", fill: { color: opts.head || C.teal }, fontSize: 9 } }))];
  rows.forEach(r => table.push(r.map(v => ({ text: String(v), options: { color: C.ink, fill: { color: "FFFFFF" }, fontSize: 8.5 } }))));
  slide.addTable(table, {
    x, y, w: widths.reduce((a, b) => a + b, 0), h: opts.h || 2.2,
    colW: widths, border: { color: C.line, width: 0.6 }, margin: 0.06,
    valign: "mid", fit: "shrink"
  });
}

let p = 1;

{
  const s = pptx.addSlide();
  s.background = { color: "0B1220" };
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: "0B1220" }, line: { color: "0B1220" } });
  s.addShape(pptx.ShapeType.rect, { x: 0.68, y: 0.72, w: 0.14, h: 5.95, fill: { color: C.orange }, line: { color: C.orange } });
  s.addText("齐齐哈尔市", { x: 1.05, y: 1.05, w: 3.8, h: 0.34, fontSize: 15, color: "DDE7F3", bold: true, margin: 0 });
  s.addText("人工智能+科技教育\n综合实训研学基地项目方案", { x: 1.02, y: 1.55, w: 7.8, h: 1.35, fontSize: 30, color: "FFFFFF", bold: true, fit: "shrink", breakLine: false, margin: 0 });
  s.addText("按PDF项目框架重排设计版 | Project Plan Reorganized", { x: 1.07, y: 3.05, w: 5.6, h: 0.28, fontSize: 10, color: "9DB4CA", margin: 0 });
  ["政策指引", "规划设计", "研学实践PBL", "运营分析"].forEach((t, i) => {
    s.addShape(pptx.ShapeType.roundRect, { x: 1.07 + i * 2.16, y: 5.7, w: 1.7, h: 0.44, rectRadius: 0.04, fill: { color: i % 2 ? "123244" : "193228" }, line: { color: i % 2 ? C.teal : C.orange, width: 0.6 } });
    s.addText(t, { x: 1.07 + i * 2.16, y: 5.82, w: 1.7, h: 0.16, fontSize: 8.5, color: "FFFFFF", bold: true, align: "center", margin: 0 });
  });
  s.addShape(pptx.ShapeType.ellipse, { x: 9.7, y: 0.5, w: 2.3, h: 2.3, fill: { color: "0B1220", transparency: 100 }, line: { color: C.teal, transparency: 15, width: 3 } });
  s.addShape(pptx.ShapeType.ellipse, { x: 10.55, y: 3.1, w: 1.55, h: 1.55, fill: { color: "0B1220", transparency: 100 }, line: { color: C.orange, transparency: 12, width: 2.6 } });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "FRAMEWORK"); title(s, "目录重排：以PDF为主框架，PPT为内容来源", "将原PPT的政策、空间、课程、运营内容，重排至PDF的四大章节与项目逻辑。");
  const xs = [0.75, 3.75, 6.75, 9.75];
  const heads = ["01 项目综述", "02 规划设计", "03 研学实践PBL", "04 运营分析"];
  const bodies = [
    "关于我们 / 政策指引 / 市场需求 / 问题聚焦 / 项目定位 / 总体规划 / 实施意义 / 投建营模式",
    "项目选址 / 建设内容 / 展示大纲 / 空间设想 / 核心展项 / 场地设计",
    "人工智能PBL / 基础科学PBL / XR课程资源 / 评价体系 / 智慧运营",
    "主营业务 / 营收测算 / 成本分析 / 财务指标 / 实施周期 / 可持续运营"
  ];
  heads.forEach((h, i) => card(s, xs[i], 1.65, 2.55, 3.45, h, bodies[i], [C.teal, C.blue, C.green, C.orange][i]));
  s.addText("设计处理：删繁就简、补齐备注图中的新增内容，将展示型材料转为“项目论证 + 建设方案 + 课程服务 + 经营测算”的汇报结构。", { x: 0.75, y: 5.55, w: 11.7, h: 0.55, fontSize: 12, color: C.ink, bold: true, align: "center", margin: 0 });
  footer(s, p++);
}

sectionSlide("01", "项目综述", "PROJECT OVERVIEW", ["关于我们", "政策指引", "市场需求", "项目定位"], p++);

{
  const s = pptx.addSlide(); addBg(s, "01 PROJECT OVERVIEW"); title(s, "项目基础：央企资源 + 高校平台 + 地方场景", "承接PDF“关于我们”与原PPT“顶层设计”，先交代合作基础，再进入地方需求。");
  card(s, 0.7, 1.55, 3.7, 2.0, "中国教学仪器设备有限公司", "教育部所属教学科研仪器设备综合性企业，具备教育装备、软件与整体解决方案经验。", C.teal);
  card(s, 4.75, 1.55, 3.7, 2.0, "北京师范大学科技集团", "依托北师大重点学科、创新人才与科技成果转化能力，支撑课程研发、师资培育与区域应用。", C.blue);
  card(s, 8.8, 1.55, 3.7, 2.0, "齐齐哈尔市教育应用场景", "以人工智能+科技教育综合实训基地为载体，服务中小学科技教育、研学实践、课后服务与文旅融合。", C.orange);
  bullet(s, ["从“展示场馆”转为“教育服务平台”：覆盖课程、场地、师资、评价和运营。", "从“单次研学”扩展为“常态化科技教育”：校内课后、基地实训、赛事拔尖、教师培训联动。", "从“财政投入”扩展为“投建营一体化”：盘活存量资产，形成可持续现金流。"], 1.0, 4.25, 10.9, { h: 1.5, size: 12 });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "01 POLICY"); title(s, "政策指引：科学教育、AI教育、劳动实践和研学资金同步加码", "按备注要求补入新政策文件，并把政策与基地建设任务直接挂钩。");
  const items = [
    ["2021", "“双减”意见", "校外培训压减后，素质类、科技类、实践类教育需求进入学校和社会协同场景。"],
    ["2022", "义务教育劳动课程标准", "劳动课程独立设置，要求日常生活劳动、生产劳动、服务性劳动系统落地。"],
    ["2023", "加强中小学科学教育意见", "以“走出去”方式连接学校主阵地与社会大课堂，补齐课程、师资、场馆。"],
    ["2024", "加强中小学人工智能教育通知", "推动人工智能启蒙、体验、项目式学习和区域资源体系建设。"],
    ["2025", "中小学科技教育工作指南", "强调项目式STEAM活动、实践创新能力和科技教育过程评价。"],
    ["持续", "中央专项彩票公益金", "研学实践基地支持资金不超过150万元/个/年，形成政策资金申报抓手。"]
  ];
  items.forEach((r, i) => {
    const y = 1.45 + i * 0.78;
    s.addShape(pptx.ShapeType.ellipse, { x: 0.85, y: y + 0.05, w: 0.28, h: 0.28, fill: { color: i % 2 ? C.teal : C.orange }, line: { color: "FFFFFF" } });
    s.addText(r[0], { x: 1.27, y, w: 0.68, h: 0.23, fontSize: 9, bold: true, color: C.teal, margin: 0 });
    s.addText(r[1], { x: 2.05, y, w: 2.3, h: 0.23, fontSize: 10.5, bold: true, color: C.ink, margin: 0 });
    s.addText(r[2], { x: 4.45, y: y - 0.01, w: 7.7, h: 0.35, fontSize: 8.7, color: C.slate, fit: "shrink", margin: 0 });
  });
  s.addShape(pptx.ShapeType.line, { x: 0.99, y: 1.73, w: 0, h: 4.06, line: { color: C.line, width: 1.2 } });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "01 DEMAND"); title(s, "市场需求：主城区刚需、县域扩容、课后服务与素质培训共同放大", "PDF中的市场测算与原PPT运营口径统一为三类需求来源。");
  metric(s, 0.75, 1.55, 2.25, "主城区中小学生", "约10万人", "基地常态化服务核心客群", C.teal);
  metric(s, 3.25, 1.55, 2.25, "县域累计学生", "约30万人", "形成区域扩容空间", C.blue);
  metric(s, 5.75, 1.55, 2.25, "研学市场空间", "约1.39亿/年", "按主城+县域合并估算", C.orange);
  metric(s, 8.25, 1.55, 2.25, "素质培训空间", "约3.25亿/年", "AI编程、体育、艺术等", C.green);
  metric(s, 10.75, 1.55, 1.75, "课后服务", "约1.4亿/年", "科技教育场景", C.red);
  const rows = [
    ["教育资源不均衡", "设备更新、均衡验收与数字化基础能力存在缺口", "基地提供仪器、课程、师资与智慧管理"],
    ["课后服务单一", "内容与实际需求脱节，师资与场地供给不足", "引入AI、科技、劳动、体育等非学科课程"],
    ["科技教育基础薄", "课程资源、保障机制和实践指导不足", "高校专家、企业工程师、基地实验室共同支撑"],
    ["存量资产待盘活", "地方平台公司需要新业态与现金流", "存量资产+项目公司+市场运营"]
  ];
  simpleTable(s, 0.8, 3.25, ["痛点", "表现", "基地回应"], rows, [2.15, 4.35, 4.65], { h: 2.65, head: C.slate });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "01 POSITIONING"); title(s, "项目定位：人工智能+科技教育综合实训基地", "目标是形成省内领先、具备国际视野、面向未来的综合教育新场景。");
  s.addText("打造集科技、研学、教育、文旅于一体的区域示范标杆", { x: 1.0, y: 1.55, w: 11.1, h: 0.45, fontSize: 22, bold: true, color: C.ink, align: "center", margin: 0 });
  ["国际视野", "国内前沿", "齐齐哈尔特色", "可持续运营"].forEach((t, i) => {
    const colors = [C.teal2, C.blue2, C.orange2, "EAF7EA"];
    s.addShape(pptx.ShapeType.roundRect, { x: 1.1 + i * 2.85, y: 2.45, w: 2.25, h: 1.18, rectRadius: 0.08, fill: { color: colors[i] }, line: { color: [C.teal, C.blue, C.orange, C.green][i], width: 0.8 } });
    s.addText(t, { x: 1.1 + i * 2.85, y: 2.78, w: 2.25, h: 0.28, fontSize: 15, bold: true, color: [C.teal, C.blue, C.orange, C.green][i], align: "center", margin: 0 });
  });
  card(s, 1.0, 4.35, 3.55, 1.45, "建设目标", "构建系统化、特色化综合实践课程体系；打造区域领先AI科技创新与劳动实践基地。", C.teal);
  card(s, 4.85, 4.35, 3.55, 1.45, "建设原则", "五育并举、前沿科技、系统课程、学段衔接、协同育人、开放共享。", C.blue);
  card(s, 8.7, 4.35, 3.55, 1.45, "基地特色", "AI与科技创新、劳动与技能实践、国防与团队协作、分层课程体系。", C.orange);
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "01 MODEL"); title(s, "投建营一体化：以存量资产改造撬动教育服务与城市新业态", "整合地方国企、项目投资公司、运营公司与教育生态企业，形成建设和运营闭环。");
  const nodes = [
    ["地方国企/平台公司", "资产与政策保障"],
    ["项目投资公司", "投资建设与融资"],
    ["项目运营公司", "课程、师资、招生、运营"],
    ["学校/家庭/主管部门", "稳定需求与评价反馈"]
  ];
  nodes.forEach((n, i) => {
    const x = 0.85 + i * 3.05;
    card(s, x, 1.9, 2.45, 1.35, n[0], n[1], [C.teal, C.blue, C.orange, C.green][i]);
    if (i < 3) s.addShape(pptx.ShapeType.chevron, { x: x + 2.55, y: 2.34, w: 0.34, h: 0.42, fill: { color: C.line }, line: { color: C.line } });
  });
  bullet(s, [
    "以10年特许运营权为核心，形成可预期的经营周期。",
    "主城区学生研学与校内课后科技活动提供基础流量，叠加专项资金申报。",
    "运营公司向资产担保方提供保底收益，增强资产信用并支撑平台公司转型。"
  ], 1.1, 4.15, 10.8, { h: 1.3, size: 12 });
  footer(s, p++);
}

sectionSlide("02", "规划设计", "PLANNING & DESIGN", ["项目选址", "建设内容", "展示大纲", "核心展项"], p++);

{
  const s = pptx.addSlide(); addBg(s, "02 SITE"); title(s, "项目选址与建设规模：盘活既有场地，快速形成示范标杆", "承接PDF规划设计章节，以齐齐哈尔市职业教育中心现有基础设施为改造对象。");
  card(s, 0.8, 1.55, 3.5, 2.05, "选址", "黑龙江省齐齐哈尔市龙沙区文化大街40号，齐齐哈尔市职业教育中心。", C.teal);
  metric(s, 4.65, 1.55, 2.1, "拟改建面积", "16000㎡", "不涉及新增土地指标", C.blue);
  metric(s, 6.95, 1.55, 2.1, "总体投资", "1.5亿元", "改建+设备+系统集成", C.orange);
  metric(s, 9.25, 1.55, 2.5, "目标定位", "全国标杆", "人工智能+科技教育示范", C.green);
  bullet(s, [
    "建设周期按备注要求具体化：建议6个月完成一期改造、设备进场、课程筹备与试运营。",
    "空间组织从单一展陈转为“体验中心+实践中心+互联网学校+智慧体育+低空产业”的复合载体。",
    "既服务本地中小学常态化科技教育，也承接研学、赛事、教师培训、亲子营等多元场景。"
  ], 1.05, 4.25, 10.9, { h: 1.45, size: 11.5 });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "02 CONSTRUCTION"); title(s, "建设内容：五类中心构成“研学+实训+平台+体育+低空”组合", "将PDF建设内容与原PPT空间载体合并，突出可落地面积与功能。");
  const rows = [
    ["人工智能+科技研学体验中心", "8000㎡", "航空航天、自然科学、新兴产业、人工智能等主题体验区"],
    ["人工智能+科技教育实践中心", "4000㎡", "30间实践教室、教学具、师资与STEAM项目式活动"],
    ["人工智能+互联网学校", "2000㎡", "直播平台、教师教研、课程资源共享与远程培训"],
    ["人工智能+智慧体育中心", "2000㎡", "AI视觉运动算法、体测、教学、锻炼与评价闭环"],
    ["人工智能+低空产业科技中心", "4000㎡", "低空、研学、文旅、体验四大场景与无人机飞手训练"]
  ];
  simpleTable(s, 0.72, 1.55, ["功能模块", "面积", "建设重点"], rows, [3.0, 1.35, 7.5], { h: 4.25, head: C.teal });
  s.addText("补充调整：室内新增AI体育类空间；新兴产业主题扩展为新材料、新制造、新能源、新国防与无人机低空经济。", { x: 0.9, y: 6.25, w: 11.3, h: 0.3, fontSize: 10.5, color: C.ink, bold: true, align: "center", margin: 0 });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "02 MASTERPLAN"); title(s, "总体布局：一核四基三区六中心", "用原PPT总体布局支撑PDF规划设计章节，明确功能分区。");
  s.addShape(pptx.ShapeType.ellipse, { x: 5.35, y: 2.3, w: 2.6, h: 1.2, fill: { color: C.teal2 }, line: { color: C.teal, width: 1.2 } });
  s.addText("研学教育基地\n智慧管理中心", { x: 5.55, y: 2.58, w: 2.2, h: 0.46, fontSize: 13, bold: true, color: C.teal, align: "center", fit: "shrink", margin: 0 });
  const around = [
    ["AI教育中心", 1.0, 1.55, C.teal],
    ["科学探索中心", 3.2, 4.95, C.blue],
    ["劳动教育中心", 8.05, 4.95, C.green],
    ["国防教育中心", 10.2, 1.55, C.orange],
    ["文化传承中心", 1.05, 4.0, C.slate],
    ["研学服务中心", 10.2, 4.0, C.red]
  ];
  around.forEach(a => card(s, a[1], a[2], 2.0, 0.92, a[0], "", a[3]));
  ["教学实践区", "生活配套区", "户外拓展区"].forEach((t, i) => {
    s.addShape(pptx.ShapeType.roundRect, { x: 4.0 + i * 1.85, y: 1.0, w: 1.45, h: 0.45, rectRadius: 0.05, fill: { color: "FFFFFF" }, line: { color: C.line } });
    s.addText(t, { x: 4.0 + i * 1.85, y: 1.13, w: 1.45, h: 0.14, fontSize: 8, color: C.ink, bold: true, align: "center", margin: 0 });
  });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "02 THEMES"); title(s, "展示大纲：四大主题承接体验中心内容", "根据PDF展示大纲，并按备注将部分“展厅型内容”转向课程与互动体验。");
  const themes = [
    ["乾坤天行\n航空航天", "问天五千年、北斗之路、星联万物、月宫探秘、火星移民"],
    ["格物致知\n自然科学", "数学之趣、光影之绚、电磁之奥、动力之源、科学之魅"],
    ["日新月异\n新兴产业", "新能源、新材料、新信息技术、新制造、低空经济、新国防"],
    ["长风破浪\n人工智能", "具身智能、大模型、AI+体育、AI+科技、AI+安全、AI+职业发展"]
  ];
  themes.forEach((t, i) => {
    card(s, 0.75 + (i % 2) * 6.05, 1.55 + Math.floor(i / 2) * 2.3, 5.45, 1.65, t[0], t[1], [C.orange, C.blue, C.green, C.teal][i]);
  });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "02 CORE DISPLAY"); title(s, "核心展项：从“看展”升级为“沉浸体验+动手探究”", "航空航天、自然科学、新兴产业与人工智能展项统一纳入教学任务链。");
  const rows = [
    ["航空航天", "火箭森林、天和号核心舱、北斗之路、月宫探秘、火星移民", "航天精神、空间想象、工程系统思维"],
    ["自然科学", "数学、光影、电磁、动力、生命与地球宇宙", "观察、实验、建模、现象解释"],
    ["新兴产业", "新能源、新材料、新制造、智慧农业、低空经济、新国防", "产业认知、技术应用、职业启蒙"],
    ["人工智能", "机器人、大模型、AI体育、AI安全/司法、AI心理、职业发展", "算法思维、人机协同、项目实践"]
  ];
  simpleTable(s, 0.75, 1.55, ["主题", "核心展项", "教育转化"], rows, [1.7, 5.1, 4.95], { h: 4.05, head: C.slate });
  s.addText("备注图要求已并入：国防教育强调内容丰富和互动体验；新增无人机飞手、智能种植、智慧体育、新材料/新制造/新能源/新国防。", { x: 0.9, y: 6.05, w: 11.3, h: 0.42, fontSize: 10.3, color: C.ink, bold: true, align: "center", margin: 0 });
  footer(s, p++);
}

sectionSlide("03", "研学实践PBL", "STUDY TOUR & PBL", ["场地设计", "人工智能PBL", "基础科学PBL", "XR资源"], p++);

{
  const s = pptx.addSlide(); addBg(s, "03 SITE DESIGN"); title(s, "场地设计：从主题教室到综合实践场景", "把原PPT空间图片页转化为可汇报的功能清单。");
  const blocks = [
    ["AI教育中心", "启智发明家、虚拟现实、人工智能教学、无人机、3D打印、少儿工程学院"],
    ["科学探索中心", "宇宙空间、八大行星称重、VR太空、航天工程、基础科学实验"],
    ["劳动教育中心", "标准种植、水培种植、烘焙、养殖、烹饪、茶艺与室外农事"],
    ["国防与户外拓展", "射艺、攀岩、真人CS、队列训练、无人机飞手训练、低空安全"],
    ["生活与办公配套", "住宿、餐厅、创意办公、图书休闲、后勤保障"]
  ];
  blocks.forEach((b, i) => card(s, 0.75 + (i % 3) * 4.05, 1.55 + Math.floor(i / 3) * 2.1, i < 3 ? 3.55 : 5.45, 1.5, b[0], b[1], [C.teal, C.blue, C.green, C.orange, C.slate][i]));
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "03 CURRICULUM"); title(s, "课程编排原则：政策对标、学生主体、实践生成、科学评价", "对齐《综合实践活动课程指导纲要》和中小学科技教育政策要求。");
  const principles = [
    ["遵循指导纲要", "课程内容、目标和实施方式贴合国家课程精神。"],
    ["学生主体性", "通过项目式学习、合作学习提升自主学习能力。"],
    ["主动实践", "在做中学、学中做，鼓励开放生成与知识迁移。"],
    ["因材施教", "按小学、初中、高中设计分层递进内容。"],
    ["科学评价体系", "过程性评价+结果评价，关注态度、能力、协作与成果。"]
  ];
  principles.forEach((it, i) => card(s, 0.9 + (i % 3) * 3.95, 1.55 + Math.floor(i / 3) * 2.15, i < 3 ? 3.35 : 5.2, 1.5, it[0], it[1], [C.teal, C.blue, C.orange, C.green, C.red][i]));
  s.addText("评价体系按备注补强：支持家长端推送、过程数据沉淀、学生综合素质档案与基地运营质量分析。", { x: 1.0, y: 6.12, w: 11.0, h: 0.3, fontSize: 10.3, bold: true, color: C.ink, align: "center", margin: 0 });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "03 AI PBL"); title(s, "人工智能PBL：从启蒙体验到竞赛拔尖", "将PDF人工智能课程体系与原PPT AI中心内容合并为四级课程路径。");
  const stages = [
    ["普及", "AI生活应用、人类智能与人工智能、传感器认知"],
    ["兴趣", "机器人、无人机、虚拟现实、智能家居、智慧校园项目"],
    ["提高", "Python编程、机器学习、路径规划、AI视觉、语音识别"],
    ["竞赛", "WRC、优创未来、智造未来、白名单赛事衔接"]
  ];
  stages.forEach((st, i) => {
    s.addShape(pptx.ShapeType.roundRect, { x: 0.9 + i * 3.0, y: 2.0, w: 2.35, h: 2.1, rectRadius: 0.05, fill: { color: ["DFF5F1", "E7F0FF", "FFF2CC", "EAF7EA"][i] }, line: { color: [C.teal, C.blue, C.orange, C.green][i], width: 1 } });
    s.addText(st[0], { x: 0.9 + i * 3.0, y: 2.28, w: 2.35, h: 0.32, fontSize: 18, bold: true, color: [C.teal, C.blue, C.orange, C.green][i], align: "center", margin: 0 });
    s.addText(st[1], { x: 1.12 + i * 3.0, y: 2.88, w: 1.9, h: 0.78, fontSize: 8.8, color: C.ink, fit: "shrink", align: "center", margin: 0 });
  });
  bullet(s, ["覆盖小学低段至高中，形成图形化编程、Python编程、智能硬件、机器人与无人机多条路径。", "以真实任务驱动：未来社区、智慧工厂、智慧景区、超能行动、飞手训练等项目场景。"], 1.1, 5.05, 10.6, { h: 0.8, size: 11 });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "03 SCIENCE PBL"); title(s, "基础科学PBL：现象、实验、工程与伦理递进", "将基础科学课程按学段和能力要求重排，便于学校排课与评价。");
  const rows = [
    ["小学低中段", "生命认知启蒙、自然现象观察、地球与宇宙", "全息动态场景、3D生物模型、天体运动模拟"],
    ["小学高段-初中", "实验技能规范、物理化学原理、地球与生命系统", "全息显微镜、电路设计、生态系统模型"],
    ["高中阶段", "量子与微观世界、材料合成、工程实践与伦理决策", "分子运动模拟、DNA结构、晶体结构、复杂系统模拟"],
    ["XR扩展", "安全教育、德育、STEAM编程、虚拟实验", "20类安全主题、红色德育场景、L1-L9项目式编程"]
  ];
  simpleTable(s, 0.78, 1.55, ["学段", "课程主线", "技术/教具场景"], rows, [2.0, 4.45, 4.95], { h: 4.4, head: C.green });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "03 SMART PLATFORM"); title(s, "智慧运营与评价：把学习过程转化为可追踪、可反馈、可决策的数据", "原PPT智慧管理系统与备注图评价要求合并。");
  const rows = [
    ["学生", "课程参与、任务成果、能力表现、竞赛路径", "形成综合素质档案"],
    ["家长", "活动通知、过程照片、评价报告、成长建议", "实现过程性结果推送"],
    ["学校", "排期申请、车辆定位、班级评价、课程反馈", "提升组织效率"],
    ["基地运营", "客流、展项完好率、课程消耗、师资排班", "辅助精细化运营"],
    ["主管部门", "区域参与数据、教育质量指标、资金项目依据", "支撑监管与决策"]
  ];
  simpleTable(s, 0.78, 1.45, ["角色", "系统功能", "价值"], rows, [1.6, 5.55, 4.35], { h: 4.55, head: C.teal });
  s.addText("输出：学生综合素质评价表、课程过程性评价数据、基地运营质量看板、区域科技教育服务数据。", { x: 0.9, y: 6.15, w: 11.2, h: 0.26, fontSize: 10.2, color: C.ink, bold: true, align: "center", margin: 0 });
  footer(s, p++);
}

sectionSlide("04", "运营分析", "OPERATION & FINANCE", ["主营业务", "营收测算", "成本分析", "财务指标"], p++);

{
  const s = pptx.addSlide(); addBg(s, "04 BUSINESS"); title(s, "主营业务：以研学实训为基本盘，叠加平台、培训与衍生业务", "按PDF运营分析章节重新组织原PPT多元盈利模式。");
  const blocks = [
    ["人工智能+科技研学", "保障主城区与县域学生基地实践，形成稳定基础客流。"],
    ["人工智能+科技实训", "项目式STEAM、AI实验室、无人机、机器人、科学实验。"],
    ["人工智能+互联网学校", "直播教研、教师培训、课程资源共享、线上会员服务。"],
    ["其他衍生业务", "亲子营、冬夏令营、场地租赁、教具包、文创、政府项目资金。"]
  ];
  blocks.forEach((b, i) => card(s, 0.8 + (i % 2) * 6.1, 1.55 + Math.floor(i / 2) * 2.15, 5.35, 1.55, b[0], b[1], [C.teal, C.blue, C.orange, C.green][i]));
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "04 REVENUE"); title(s, "营收测算：核心业务强支撑，多元业务做补充", "结合PDF财务口径与原PPT经营模型，呈现可持续收入结构。");
  metric(s, 0.8, 1.55, 2.35, "核心业务年收入", "12700万", "一日研学、多日营、亲子营、冬夏令营", C.teal);
  metric(s, 3.45, 1.55, 2.35, "延伸教育服务", "4250万", "教师培训、课后服务、科普活动", C.blue);
  metric(s, 6.1, 1.55, 2.35, "产品与文创", "114万", "教具包、纪念品、出版教材", C.orange);
  metric(s, 8.75, 1.55, 2.35, "场地与租赁", "105万", "团建、会议、拍摄", C.green);
  metric(s, 11.4, 1.55, 1.2, "资助", "280万", "专项资金", C.red);
  const rows = [
    ["PDF财务测算口径", "运营期第2年起收入约8676万元/年，10年收入合计约8.34亿元"],
    ["PPT业务拓展口径", "多元业务合计约1.76亿元/年，作为完整市场化经营上限情景"],
    ["建议汇报口径", "以PDF审慎测算做财务底盘，以PPT多元业务说明增长空间"]
  ];
  simpleTable(s, 1.0, 3.65, ["口径", "表达方式"], rows, [3.0, 8.0], { h: 1.95, head: C.slate });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "04 INVESTMENT"); title(s, "投资与成本：1.5亿元建设投入，运营成本以人力与直接服务为主", "把PDF投资测算、成本分析与原PPT利润预估统一为一页。");
  const rows = [
    ["建设投入", "15000万元", "工程费用5000万、设备购置8000万、策划设计/系统集成等2000万"],
    ["人员薪酬", "约1035万元/年", "教培老师、非学科老师、讲解员、管理支撑、运营与辅助人员"],
    ["直接成本", "约2141万元/年", "交通、餐费、耗材、保险、销售招生等"],
    ["运营维护", "约432万元/年", "场地维修、水电暖及日常杂费"],
    ["利润目标", "健康净利率", "以课程更新、客流保障、资金申报和多元业务保持现金流稳定"]
  ];
  simpleTable(s, 0.75, 1.45, ["项目", "金额/指标", "说明"], rows, [2.0, 2.2, 7.2], { h: 4.65, head: C.orange });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "04 SCHEDULE"); title(s, "实施计划：6个月改造建设 + 3个月试运营 + 常态化运营", "按备注要求将建设时间规划具体化，便于政府与学校排期。");
  const stages = [
    ["第1月", "立项启动", "资产交接、深化设计、招采清单、课程路线确认"],
    ["第2-3月", "改造施工", "主题教室、展项基础、住宿餐饮与后勤区域改造"],
    ["第4月", "设备进场", "AI、无人机、VR/XR、智慧体育、科学实验设备安装调试"],
    ["第5月", "团队筹备", "团队搭建、师资培训、课程研发、耗材筹备"],
    ["第6月", "试运营准备", "排期对接、市场宣传、安全演练、系统上线"],
    ["第7-9月", "试运营", "按50%负荷承接流量，收集评价数据并优化"],
    ["第10月起", "正式运营", "满负荷承接，每周分批，滚动更新课程"]
  ];
  stages.forEach((st, i) => {
    const x = 0.75 + (i % 4) * 3.1, y = 1.55 + Math.floor(i / 4) * 2.1;
    card(s, x, y, i === 6 ? 5.9 : 2.65, 1.42, st[0] + "  " + st[1], st[2], [C.teal, C.blue, C.orange, C.green][i % 4]);
  });
  footer(s, p++);
}

{
  const s = pptx.addSlide(); addBg(s, "04 SUSTAINABILITY"); title(s, "可持续运营保障：课程、品牌、生态和客户关系四轮驱动", "从一次性建设转向长期经营。");
  const items = [
    ["课程持续更新", "每学期更新20%课程内容，保持AI、科技、劳动与XR资源前沿性。"],
    ["品牌传播", "打造基地IP，通过短视频、直播、教育展会、研学线路扩大影响力。"],
    ["合作网络", "与高校、科协、文旅、出版社、企业共建课程、赛事和项目。"],
    ["CRM系统", "建立学校、家庭、学生档案，精准推送服务并提升满意度。"]
  ];
  items.forEach((it, i) => card(s, 0.8 + (i % 2) * 6.1, 1.6 + Math.floor(i / 2) * 2.15, 5.35, 1.55, it[0], it[1], [C.teal, C.blue, C.orange, C.green][i]));
  s.addText("最终形成：教育质量提升 + 学生减负增效 + 国企资产盘活 + 文旅新业态 + 城市科技教育新名片。", { x: 1.0, y: 6.08, w: 11.2, h: 0.34, fontSize: 12, bold: true, color: C.ink, align: "center", margin: 0 });
  footer(s, p++);
}

{
  const s = pptx.addSlide();
  s.background = { color: "0B1220" };
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: "0B1220" }, line: { color: "0B1220" } });
  s.addText("汇报结束", { x: 1.05, y: 2.25, w: 4.0, h: 0.55, fontSize: 30, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("齐齐哈尔市人工智能+科技教育综合实训研学基地项目方案", { x: 1.08, y: 3.05, w: 6.2, h: 0.3, fontSize: 12, color: "B7C7D8", margin: 0 });
  s.addText("谢谢观看", { x: 1.08, y: 4.55, w: 2.1, h: 0.35, fontSize: 18, color: C.orange, bold: true, margin: 0 });
  s.addShape(pptx.ShapeType.ellipse, { x: 8.9, y: 1.05, w: 2.9, h: 2.9, fill: { color: "0B1220", transparency: 100 }, line: { color: C.teal, transparency: 8, width: 3.2 } });
  s.addShape(pptx.ShapeType.ellipse, { x: 9.9, y: 3.95, w: 1.8, h: 1.8, fill: { color: "0B1220", transparency: 100 }, line: { color: C.orange, transparency: 8, width: 2.8 } });
  footer(s, p++);
}

pptx.writeFile({ fileName: "C:/Users/13071/Desktop/研学基地/研学教育基地建设方案_按PDF框架重排设计.pptx" })
  .then(() => console.log("written"))
  .catch(err => {
    console.error(err);
    process.exit(1);
  });
