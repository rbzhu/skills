const pptxgen = require("pptxgenjs");

const COLORS = {
  text: '000000',
  primary: '1E3A8A',
  roleA: 'D97706',
  roleB: '0A3D8A',
  eam: '6B21A8',
  agent: '059669',
  background: 'FFFFFF',
  cardBg: 'F3F4F6'
};

function addRect(slide, x, y, w, h, color) {
  slide.addShape(pptxgen.shapes.RECTANGLE, {x, y, w, h, fill: {color}, line: {type: 'none'}});
}

function addCard(slide, x, y, w, h, accentColor) {
  addRect(slide, x, y, w, h, COLORS.cardBg);
  slide.addShape(pptxgen.shapes.RECTANGLE, {x: x, y: y, w: 0.08, h: accentColor});
}

function addBullets(slide, items, x, y, w, fontSize) {
  slide.addText(items.map(item => {
    text: item,
    options: { bullet: true, breakLine: true, fontSize: fontSize, color: COLORS.text, bullet: { color: COLORS.primary } }
  })), { x, y, w, h: 0.2, margin: 0 });
}

function addTextBox(slide, text, x, y, w, fontSize) {
  slide.addText(text, {x, y, w, h, fontSize: fontSize, color: COLORS.text});
}

// Cover
let slide = pres.addSlide();
slide.background = { color: 'EFF6FF' };
slide.addText("企业应用系统AI优化实践", {x: 1, y: 1.8, w: 8, h: 1, fontSize: 42, bold: true, color: COLORS.primary, fontFace: 'Arial'});
slide.addText("以应用系统为中心的AB角色协作与AI驱动优化", {x: 1, y: 2.8, w: 8, h: 0.6, fontSize: 24, color: COLORS.lightText, fontFace: 'Arial'});
addRect(slide, 1, 4.2, 3, 0.1, COLORS.primary);
addRect(slide, 1, 4.2, 0.5, 0.1, COLORS.agent);
slide.addText("2025年企业数字化转型", {x: 1, y: 4.5, w: 3, h: 0.4, fontSize: 14, color: COLORS.lightText, fontFace: 'Arial'});

// TOC
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "目录", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 36, bold: true, color: COLORS.primary});

const toc = [
  "01 整体架构概览", "02 AB角色定义", "03 应用系统信息聚合",
  "04 信息聚合实现方式", "05 需求会议纪要AI分析", "06 用户交互AI分析",
  "07 EAM统一合理性判断", "08 EAM判断报告生成", "09 应用Agent优化报告",
  "10 AI Agent CLI应用", "11 程序沉淀优化", "12 B角色长期方案",
  "13 人机协同工作流", "14 实施路径", "15 预期收益"
];

toc.forEach((item, i) => {
  addCard(slide, 0.5, 1.2 + i * 0.35, 8, 0.3, COLORS.primary);
  addTextBox(slide, item, {x: 0.7, y: 1.2 + i * 0.35, w: 8.3, h: 0.3, fontSize: 16, bold: true, color: COLORS.text});
});

// Architecture Overview
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "整体架构概览", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});
addCard(slide, 3.5, 1.2, 6, 1.4, COLORS.eam);
addTextBox(slide, "企业架构管理器", {x: 3.7, y: 1.3, w: 5.6, h: 0.4, fontSize: 18, bold: true, color: COLORS.eam});
addBullets(slide, ["统一合理性判断", "业务/数据/技术粗粒化", "分发优化报告给应用Agent"], 3.7, 1.0, 5.6, 14, COLORS.eam);

const apps = [
  {id: '应用1', x: 0.5}, {id: '应用2', x: 3.5}, {id: '应用N', x: 6.5}];
apps.forEach(app => {
  addCard(slide, app.x, 1.8, 2.8, 1.8, COLORS.primary);
  addTextBox(slide, app.id, {x: app.x + 1, y: 2.5, w: 0.8, h: 0.4, fontSize: 16, bold: true, color: COLORS.primary, align: 'center', valign: 'middle'});
  addTextBox(slide, 'DB+代码', {x: app.x + 0.5, y: 3.0, w: 1.8, h: 0.3, fontSize: 12, color: COLORS.text, align: 'center'});
});
addCard(slide, 1, 4.2, 8, 1.4, COLORS.agent);
addTextBox(slide, "AI Agent (优化工具)", {x: 1.2, y: 4.0, w: 7.6, h: 0.4, fontSize: 16, bold: true, color: COLORS.agent});
});

// AB Roles
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "AB角色定义", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 4.2, 3.5, COLORS.roleA);
addTextBox(slide, "角色 A", {x: 0.7, y: 1.4, w: 3.8, h: 0.4, fontSize: 20, bold: true, color: COLORS.roleA});
addBullets(slide, ["系统功能定义", "ROI计算", "商务谈判", "业务优先级"], 0.7, 2.0, 3.8, 15, COLORS.roleA);
addTextBox(slide, "不涉及技术实现", {x: 0.7, y: 5.8, w: 3.8, h: 0.4, fontSize: 13, color: COLORS.lightText});

addCard(slide, 5.3, 1.2, 4.2, 3.5, COLORS.roleB);
addTextBox(slide, "角色 B", {x: 5.5, y: 1.4, w: 3.8, h: 0.4, fontSize: 20, bold: true, color: COLORS.roleB});
addBullets(slide, ["系统功能实现", "架构设计", "技术选型", "性能优化"], 5.5, 2.0, 3.8, 15, COLORS.roleB);
addTextBox(slide, "不涉及商务决策", {x: 5.5, y: 5.8, w: 3.8, h: 0.4, fontSize: 13, color: COLORS.lightText});

addCard(slide, 0.5, 5.0, 9, 0.5, COLORS.primary);
addTextBox(slide, "协作原则：A提出'做什么'和'为什么'，B决定'怎么做'，避免越界", {x: 0.7, y: 5.0, w: 8.6, h: 0.5, fontSize: 15, color: COLORS.text});

// Application Info
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "应用系统信息聚合", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 4.8, 1.2, 5, 0.5, COLORS.primary);
addTextBox(slide, "应用系统X", {x: 5.0, y: 1.2, w: 4.6, h: 0.5, fontSize: 16, bold: true, color: COLORS.primary, align: 'center', valign: 'middle'});

const children = [
  {text: '数据库', x: 0.5, y: 2.0},
  {text: '应用代码', x: 2.0, y: 2.0},
  {text: '历史文档', x: 3.5, y: 2.0},
  {text: '用户交互', x: 5.0, y: 2.0},
  {text: '配置信息', x: 6.5, y: 2.0}
];

children.forEach(child => {
  addCard(slide, child.x, child.y, 1.5, 0.5, COLORS.agent);
  addTextBox(slide, child.text, {x: child.x + 0.1, y: child.y, w: 1.3, h: 0.5, fontSize: 11, color: COLORS.text, align: 'center', valign: 'middle'});
});

addTextBox(slide, "结构化形式（给AI）", {x: 0.5, y: 3.2, w: 4, h: 0.3, fontSize: 16, color: COLORS.text});

const formats = [
  {name: 'Agent Card', desc: '应用元数据'},
  {name: 'DB Schema', desc: '数据结构'},
  {name: 'API Spec', desc: '接口定义'},
  {name: 'Change Log', desc: '变更记录'}
];

formats.forEach((fmt, i) => {
  addCard(slide, 0.5 + i * 2.2, 2.15, 1.4, COLORS.agent);
  addTextBox(slide, fmt.name, {x: 0.7, y: 3.4, w: 1.95, h: 0.4, fontSize: 13, bold: true, color: COLORS.agent});
  addTextBox(slide, fmt.type, {x: 0.7, y: 3.8, w: 1.95, h: 0.3, fontSize: 11, color: COLORS.text});
  addTextBox(slide, fmt.desc, {x: 0.7, y: 4.2, w: 1.95, h: 0.4, fontSize: 11, color: COLORS.lightText});
});

// AI access
slide.addTable([
  [{text: '信息类型', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '来源', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '格式', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}],
  ['数据库', '实时Schema导出', '每次变更'], ['代码', 'Git Hook', '分支/提交元数据', '每次提交'], ['文档', '会议/工单', 'Markdown/JSON', '每次产生'], ['用户交互', '日志/埋点', '事件流', '实时']
], {x: 0.5, y: 1.2, w: 9, h: 2.5, colW: [2, 2.5, 2.5, 2]}, {border: {pt: 1, color: 'E5E7EB'}});
addCard(slide, 0.5, 3.5, 9, 1.8, COLORS.agent);
addTextBox(slide, "AI可访问接口", {x: 0.7, y: 3.7, w: 8.6, h: 0.4, fontSize: 16, color: COLORS.agent});
addBullets(slide, ["内网知识库 (向量数据库)", "API网关 (统一查询入口)", "消息队列 (变更事件)"], 0.7, 3.5, 9, 1.8, 15, COLORS.agent);

// Meeting Analysis
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "需求会议纪要AI分析", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.6, COLORS.primary);
addTextBox(slide, "流程：需求会议 - 录音转文字 - AI结合应用数据 - 生成建议 - 人类监督", {x: 0.7, y: 3.7, w: 8.6, h: 0.6, fontSize: 14, color: COLORS.text});

addBullets(slide, ["与现有功能的一致性", "ROI影响估算", "技术可行性评估", "依赖关系分析"], 0.7, 2.0, 3.8, 15, COLORS.agent);

addCard(slide, 0.5, 3.2, 9, 2.1, COLORS.agent);
addTextBox(slide, "AI输出示例：需求会议 → AI分析 → 修改建议（JSON格式）", {x: 0.7, y: 3.7, w: 8.6, h: 0.3, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["会议ID：REQ-2025-0228", "拟变更：新增批量导出功能", "一致性：与现有导出模块风格一致", "ROI：预计提升效率30%", "技术可行性：中等难度，可复用"], 0.7, 2.0, 3.8, 15, COLORS.agent);

addCard(slide, 0.5, 4.8, 9, 1.2, COLORS.roleA);
addTextBox(slide, "人类监督：审查AI分析结果，做最终决策", {x: 0.7, y: 4.9, w: 8.6, h: 0.6, fontSize: 14, color: COLORS.roleA});

// User Interaction
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "用户交互AI分析", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

const sources = ["操作日志", "反馈工单", "埋点数据", "客服记录"];
sources.forEach((source, i) => {
  addCard(slide, 0.5 + i * 2.2, 1.6, 2.1, 0.5, COLORS.agent);
  addTextBox(slide, source, {x: 0.5 + i * 2.2 + 0.3, y: 1.6, w: 1.55, h: 0.5, fontSize: 14, color: COLORS.agent, align: 'center', valign: 'middle'});
});

addCard(slide, 0.5, 3.9, 9, 1.5, COLORS.agent);
addTextBox(slide, "AI分析任务", {x: 0.7, y: 4.0, w: 8.6, h: 0.3, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["识别痛点模式", "发现重复需求", "评估系统可用性", "生成优化建议"], 0.7, 2.0, 3.8, 15, COLORS.agent);

addCard(slide, 0.5, 4.8, 9, 1.3, COLORS.agent);
addTextBox(slide, "AI输出：痛点识别 + 优化建议（JSON格式）", {x: 0.7, y: 4.8, w: 8.6, h: 0.9, fontSize: 13, color: COLORS.text});

// EAM Judgment
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "EAM统一合理性判断", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 3.5, 1.2, 9, 0.5, COLORS.eam);
addTextBox(slide, "企业架构管理器(EAM)职责", {x: 3.7, y: 1.3, w: 5.6, h: 0.4, fontSize: 16, bold: true, color: COLORS.eam});

slide.addTable([
  [{text: '判断维度', options: {fill: {color: COLORS.eam}, color: 'FFFFFF', bold: true}}, {text: '检查项', options: {fill: {color: COLORS.eam}, color: 'FFFFFF', bold: true}}, {text: '判断标准', options: {fill: {color: COLORS.eam}, color: 'FFFFFF', bold: true}}],
  ['业务合理性', '流程一致性、数据流向、业务规则', '符合企业业务标准'],
  ['数据合理性', '数据模型、数据质量、数据安全', '符合数据治理规范'],
  ['技术合理性', '架构合规性、技术栈一致性、性能指标', '符合技术路线图']
], {x: 0.5, y: 1.9, w: 9, h: 1.5, border: {pt: 1, color: 'E5E7EB'}, colW: [2.5, 4, 2.5, 2.5]});

addTextBox(slide, "粗粒化标准：应用级 → 模块级 → 功能级", {x: 0.5, y: 3.6, w: 9, h: 0.4, fontSize: 15, color: COLORS.text});

addCard(slide, 3.5, 4.2, 9, 0.6, COLORS.eam);
addTextBox(slide, "EAM工作流：应用信息提交 - 粗粒化处理 - 三维合理性判断 - 生成判断报告 - 分发Agent", {x: 0.7, y: 4.2, w: 8.6, h: 0.6, fontSize: 14, color: COLORS.text});

// EAM Report
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "EAM判断报告生成", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 3.2, 9, 2.1, COLORS.agent);
addTextBox(slide, "报告格式（给应用Agent）", {x: 0.7, y: 3.4, w: 8.6, h: 0.3, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, [
  "应用ID：APP-001",
  "业务合理性：PASS - 流程完整",
  "技术合理性：PASS - 技术栈一致"
], 0.7, 3.8, 15, COLORS.agent);

addCard(slide, 0.5, 4.2, 9, 1.2, COLORS.eam);
addTextBox(slide, "分发机制：消息队列推送到对应应用Agent，Agent订阅EAM事件", {x: 0.7, y: 4.0, w: 8.6, h: 0.4, fontSize: 14, color: COLORS.text});

// Agent Optimization Report
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "应用Agent优化报告", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.7, 9, 1.2, COLORS.agent);
addTextBox(slide, "优化方案示例：任务列表 + 预期ROI", {x: 0.7, y: 4.6, w: 8.6, h: 0.9, fontSize: 13, color: COLORS.text});

// CLI Application
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "AI Agent CLI应用", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});
addTextBox(slide, "页面部分CLI替换", {x: 0.5, y: 1.1, w: 4, h: 0.3, fontSize: 16, color: COLORS.text});

slide.addTable([
  [{text: '原页面操作', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: 'CLI命令', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: '说明', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}],
  ["打开列表页", "app list --filter status=active", "查询应用列表"],
  ["打开详情页", "app show APP-001", "查看应用详情"],
  ["编辑配置", "app config edit APP-001", "编辑配置"],
  ["批量操作", "app batch export --format csv", "批量导出"],
  ["状态查询", "app health check APP-001", "健康检查"]
], {x: 0.5, y: 1.1, w: 9, h: 2.2, colW: [2.5, 4, 2.5]});

addCard(slide, 0.5, 3.7, 9, 1.5, COLORS.agent);
addTextBox(slide, "CLI优势：可脚本化、可集成CI/CD、可远程执行、有审计日志", {x: 0.7, y: 3.9, w: 8.6, h: 0.6, fontSize: 15, color: COLORS.text});

// Program Sedimentation
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "程序沉淀优化", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.5, COLORS.agent);
addTextBox(slide, "当前问题", {x: 0.5, y: 1.1, w: 4, h: 0.3, fontSize: 16, color: COLORS.text});
addBullets(slide, ["代码重复造轮子", "知识散落各处", "最佳实践不统一"], 0.5, 1.1, 3.8, 15);

addTextBox(slide, "优化方向", {x: 0.5, y: 2.3, w: 4, h: 0.3, fontSize: 16, color: COLORS.text});

slide.addTable([
  [{text: '类型', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: 'AI作用', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: '沉淀形式', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}],
  ['通用组件', '识别可复用代码'],
  ['最佳实践', '提取模式'],
  ['业务规则', '抽象规则'],
  ['数据模型', '标准化']
], {x: 0.5, y: 2.7, w: 9, h: 1.5, border: {pt: 1, color: 'E5E7EB'}, colW: [2, 3, 4]});

addCard(slide, 0.5, 4.4, 9, 1.2, COLORS.agent);
addTextBox(slide, "AI优化：代码库扫描 - 识别重复模式 - 提取组件 - 生成合并建议", {x: 0.7, y: 4.4, w: 8.6, h: 0.6, fontSize: 14, color: COLORS.text});

// B Role Long-term Plan
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "B角色长期方案", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

addTextBox(slide, "B负责：长期技术演进方案", {x: 0.5, y: 1.1, w: 9, h: 0.3, fontSize: 16, color: COLORS.text});

const roadmap = [
  {level: "当前", items: ["单体应用", "MySQL", "Redis", "JSP", "简单调用"]},
  {level: "中期", items: ["微服务化", "PostgreSQL", "多级缓存", "React", "Agent编排"]},
  {level: "长期", items: ["云原生+Serverless", "分库分表", "智能缓存", "Next.js", "自建Agent生态"]}
];

const phaseX = [0.5, 3.5, 6.5];
roadmap.forEach((phase, i) => {
  addCard(slide, phaseX[i], 1.5, 2.9, 2.2, COLORS.roleB);
  addTextBox(slide, phase.level, {x: phaseX[i] + 0.2, y: 1.7, w: 2.5, h: 0.4, fontSize: 16, bold: true, color: COLORS.roleB});
  addBullets(slide, [
    phase.items[0],
    phase.items[1],
    phase.items[2],
    phase.items[3],
    phase.items[4]
  ], phaseX[i] + 0.2, 2.2, 2.5, 11, COLORS.roleB);
});

addCard(slide, 0.5, 4.0, 9, 1.5, COLORS.roleB);
addTextBox(slide, "方案产出：分阶段实施计划、每阶段ROI评估、风险点识别、回退方案", {x: 0.7, y: 4.0, w: 8.6, h: 0.6, fontSize: 14, color: COLORS.text});

// Human-AI Collaboration
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "人机协同工作流", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

const workflowSteps = [
  {num: "1", text: "应用系统信息聚合", type: "自动化", color: COLORS.agent},
  {num: "2", text: "需求会议/用户交互记录", type: "", color: COLORS.text},
  {num: "3", text: "AI分析+建议生成", type: "", color: COLORS.agent},
  {num: "4", text: "人类监督决策", type: "(A/B各司其职)", color: COLORS.roleA},
  {num: "5", text: "EAM统一合理性判断", type: "", color: COLORS.eam},
  {num: "6", text: "分发应用Agent", type: "(生成优化报告)", color: COLORS.agent},
  {num: "7", text: "人类监督执行", type: "", color: COLORS.roleA},
  {num: "8", text: "CLI操作/沉淀优化", type: "(渐进替换)", color: COLORS.agent},
  {num: "9", text: "循环反馈", type: "", color: COLORS.primary}
];

workflowSteps.forEach((step, i) => {
  const stepY = 1.1 + i * 0.48;
  addCard(slide, 0.5, stepY, 9, 0.4, step.color);
  addTextBox(slide, step.num + ". " + step.text, {x: 0.7, y: stepY, w: 8.6, h: 0.4, fontSize: 13, color: COLORS.text});
});

addCard(slide, 0.5, 4.8, 9, 0.7, COLORS.primary);
addTextBox(slide, "关键协同点：AI提供数据支持，人类做决策；AI生成方案，人类评估可行；AI执行操作，人类确认结果", {x: 0.7, y: 4.8, w: 8.6, h: 0.6, fontSize: 13, color: COLORS.text});

// Implementation Path
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "实施路径", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

const phases = [
  {name: "阶段1：基础设施", time: "1-2月", tasks: ["建立信息聚合机制", "构建AI可访问接口", "部署EAM系统"], color: COLORS.primary},
  {name: "阶段2：试点应用", time: "3-4月", tasks: ["选择2-3个应用试点", "验证AB角色协作", "测试AI分析效果"], color: COLORS.agent},
  {name: "阶段3：全面推广", time: "5-8月", tasks: ["覆盖全部应用", "CLI逐步替换页面", "程序沉淀优化"], color: COLORS.roleB},
  {name: "阶段4：持续优化", time: "持续", tasks: ["收集反馈", "调整EAM规则", "优化Agent能力"], color: COLORS.eam}
];

const phaseX = [0.5, 3.5, 6.5];
phases.forEach((phase, i) => {
  addCard(slide, phaseX[i], 1.5, 2.9, 2.2, phase.color);
  addTextBox(slide, phase.name, {x: phaseX[i] + 0.2, y: 1.7, w: 2.5, h: 0.4, fontSize: 14, bold: true, color: phase.color});
  addBullets(slide, phase.tasks, phaseX[i] + 0.2, 2.2, 11, phase.color);
});

// Expected Benefits
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "预期收益", {x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true, color: COLORS.primary});

slide.addTable([
  [{text: '收益类型', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '预期提升', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '说明', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}],
  ["决策效率", "50%", "AI数据分析 vs 人工分析"],
  ["优化准确性", "40%", "EAM统一标准 vs 个人经验"],
  ["重复工作减少", "60%", "CLI自动化 vs 页面操作"],
  ["知识沉淀", "80%", "程序沉淀 vs 散落各处"],
  ["整体ROI", "3-6个月回本", "综合效率提升"]
], {x: 0.5, y: 1.2, w: 9, h: 2.2, colW: [2.5, 1.5, 5]});

addCard(slide, 0.5, 3.7, 9, 1.2, COLORS.agent);
addTextBox(slide, "核心收益：AI驱动优化，人机协同增效，程序沉淀积累，持续迭代提升", {x: 0.7, y: 3.9, w: 8.6, h: 0.6, fontSize: 15, color: COLORS.text});

// Closing
slide = pres.addSlide();
slide.background = { color: 'EFF6FF' };
addTextBox(slide, "以应用为中心，AI驱动优化", {x: 1, y: 2.2, w: 8, h: 1, fontSize: 36, bold: true, color: COLORS.primary});

addRect(slide, 3.5, 4.2, 0.08, COLORS.agent);

addTextBox(slide, "Q & A", {x: 3.5, y: 4.4, w: 3, h: 0.6, fontSize: 28, color: COLORS.lightText});

// Save
pres.writeFile({ fileName: "d:/workspace/document/企业应用系统AI优化.pptx" });
