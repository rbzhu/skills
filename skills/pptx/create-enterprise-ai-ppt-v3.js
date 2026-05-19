const pptxgen = require("pptxgenjs");

let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'AI Training';
pres.title = '企业应用系统AI优化实践';

const COLORS = {
  text: '000000',
  primary: '1E3A8A',
  roleA: 'D97706',
  roleB: '0A3D8A',
  eam: '6B21A8',
  agent: '059669',
  background: 'FFFFFF',
  cardBg: 'F3F4F6',
  lightText: '6B7280'
};

function addRect(slide, x, y, w, h, color) {
  slide.addShape(pres.shapes.RECTANGLE, {x, y, w, h, fill: {color}, line: {type: 'none'}});
}

function addCard(slide, x, y, w, h, accentColor) {
  addRect(slide, x, y, w, h, COLORS.cardBg);
  addRect(slide, x, y, 0.08, h, accentColor);
}

function addBullets(slide, items, x, y, w, fontSize, bulletColor) {
  slide.addText(items.map(item => ({
    text: item,
    options: { bullet: true, breakLine: true, fontSize, color: COLORS.text, bullet: { color: bulletColor || COLORS.primary } }
  })), { x, y, w, margin: 0 });
}

function addTextBox(slide, text, options) {
  slide.addText(text, options);
}

// Cover
let slide = pres.addSlide();
slide.background = { color: 'EFF6FF' };
addTextBox(slide, "企业应用系统AI优化实践", {x: 1, y: 1.8, w: 8, fontSize: 42, bold: true, color: COLORS.primary, fontFace: 'Arial'});
addTextBox(slide, "以应用系统为中心的AB角色协作与AI驱动优化", {x: 1, y: 2.8, w: 8, fontSize: 24, color: COLORS.lightText, fontFace: 'Arial'});
addRect(slide, 1, 4.2, 3, 0.1, COLORS.primary);
addRect(slide, 1, 4.2, 0.5, 0.1, COLORS.agent);
addTextBox(slide, "2025年企业数字化转型", {x: 1, y: 4.5, w: 3, fontSize: 14, color: COLORS.lightText, fontFace: 'Arial'});

// TOC
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "目录", {x: 0.5, y: 0.4, w: 9, fontSize: 36, bold: true, color: COLORS.primary});

const toc = [
  "01 整体架构概览", "02 AB角色定义", "03 应用系统信息聚合",
  "04 信息聚合实现方式", "05 需求会议纪要AI分析", "06 用户交互AI分析",
  "07 EAM统一合理性判断", "08 EAM判断报告生成", "09 应用Agent优化报告",
  "10 AI Agent CLI应用", "11 程序沉淀优化", "12 B角色长期方案",
  "13 人机协同工作流", "14 实施路径", "15 预期收益"
];

toc.forEach((item, i) => {
  addCard(slide, 0.5, 1.2 + i * 0.35, 8, 0.3, COLORS.primary);
  addTextBox(slide, item, {x: 0.7, y: 1.2 + i * 0.35, w: 8.3, fontSize: 16, bold: true, color: COLORS.text});
});

// Architecture Overview
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "整体架构概览", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});
addCard(slide, 3.5, 1.2, 6, 1.4, COLORS.eam);
addTextBox(slide, "企业架构管理器 (EAM)", {x: 3.7, y: 1.3, w: 5.6, fontSize: 18, bold: true, color: COLORS.eam});
addBullets(slide, ["统一合理性判断", "业务/数据/技术粗粒化", "分发优化报告给应用Agent"], 3.7, 1.6, 5.6, 14, COLORS.eam);

const apps = [
  {id: '应用1', x: 0.5}, {id: '应用2', x: 3.5}, {id: '应用N', x: 6.5}
];
apps.forEach(app => {
  addCard(slide, app.x, 2.8, 2.8, 1.2, COLORS.primary);
  addTextBox(slide, app.id, {x: app.x + 1, y: 3.1, w: 0.8, fontSize: 16, bold: true, color: COLORS.primary, align: 'center', valign: 'middle'});
  addTextBox(slide, 'DB+代码+文档', {x: app.x + 0.5, y: 3.5, w: 1.8, fontSize: 11, color: COLORS.text, align: 'center'});
});
addCard(slide, 1, 4.2, 8, 1.2, COLORS.agent);
addTextBox(slide, "AI Agent (优化工具)", {x: 1.2, y: 4.3, w: 7.6, fontSize: 16, bold: true, color: COLORS.agent});

// AB Roles
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "AB角色定义", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 4.2, 2.5, COLORS.roleA);
addTextBox(slide, "角色 A (商务)", {x: 0.7, y: 1.4, w: 3.8, fontSize: 20, bold: true, color: COLORS.roleA});
addBullets(slide, ["系统功能定义", "ROI计算", "商务谈判", "业务优先级"], 0.7, 1.9, 3.8, 15, COLORS.roleA);
addTextBox(slide, "不涉及技术实现", {x: 0.7, y: 3.3, w: 3.8, fontSize: 13, color: COLORS.lightText});

addCard(slide, 5.3, 1.2, 4.2, 2.5, COLORS.roleB);
addTextBox(slide, "角色 B (技术)", {x: 5.5, y: 1.4, w: 3.8, fontSize: 20, bold: true, color: COLORS.roleB});
addBullets(slide, ["系统功能实现", "架构设计", "技术选型", "性能优化"], 5.5, 1.9, 3.8, 15, COLORS.roleB);
addTextBox(slide, "不涉及商务决策", {x: 5.5, y: 3.3, w: 3.8, fontSize: 13, color: COLORS.lightText});

addCard(slide, 0.5, 3.9, 9, 1.0, COLORS.primary);
addTextBox(slide, "协作原则：A提出'做什么'和'为什么'，B决定'怎么做'，避免越界", {x: 0.7, y: 4.1, w: 8.6, fontSize: 14, color: COLORS.text});

// Application Info
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "应用系统信息聚合", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 3.5, 1.2, 6, 0.5, COLORS.primary);
addTextBox(slide, "应用系统X (中心单元)", {x: 3.7, y: 1.3, w: 5.6, fontSize: 16, bold: true, color: COLORS.primary, align: 'center', valign: 'middle'});

addCard(slide, 0.5, 2.0, 9, 1.2, COLORS.agent);
addTextBox(slide, "以应用系统为单元聚合", {x: 0.7, y: 2.1, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["数据库 (Schema + 数据快照)", "应用代码 (Git仓库 + 分支记录)", "历史文档 (需求变更记录 + 会议纪要)", "用户交互 (反馈记录 + 用例库)", "配置信息 (环境参数 + 依赖关系)"], 0.7, 2.4, 8.6, 12, COLORS.agent);

addCard(slide, 0.5, 3.4, 9, 0.4, COLORS.primary);
addTextBox(slide, "结构化形式（给AI）", {x: 0.7, y: 3.5, w: 8.6, fontSize: 14, bold: true, color: COLORS.primary});

const formats = [
  {name: 'Agent Card', type: 'JSON', desc: '应用元数据'},
  {name: 'DB Schema', type: 'YAML', desc: '数据结构'},
  {name: 'API Spec', type: 'OpenAPI', desc: '接口定义'},
  {name: 'Change Log', type: 'Time', desc: '变更记录'}
];

formats.forEach((fmt, i) => {
  addCard(slide, 0.5 + i * 2.2, 3.9, 2.1, 0.9, COLORS.agent);
  addTextBox(slide, fmt.name, {x: 0.7 + i * 2.2, y: 4.0, w: 1.7, fontSize: 12, bold: true, color: COLORS.agent});
  addTextBox(slide, fmt.type, {x: 0.7 + i * 2.2, y: 4.3, w: 1.7, fontSize: 10, color: COLORS.text});
  addTextBox(slide, fmt.desc, {x: 0.7 + i * 2.2, y: 4.5, w: 1.7, fontSize: 10, color: COLORS.lightText});
});

// AI Access
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "信息聚合实现方式", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

slide.addTable([
  [{text: '信息类型', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '来源', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '结构化格式', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '更新频率', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}],
  ['数据库', '实时Schema导出', 'YAML/DML', '每次变更'],
  ['代码', 'Git Hook', '分支/提交元数据', '每次提交'],
  ['文档', '会议/工单', 'Markdown/JSON', '每次产生'],
  ['用户交互', '日志/埋点', '事件流', '实时']
], {x: 0.5, y: 1.0, w: 9, border: {pt: 1, color: 'E5E7EB'}, colW: [2, 2.5, 2.5, 2]});

addCard(slide, 0.5, 3.2, 9, 1.8, COLORS.agent);
addTextBox(slide, "AI可访问接口", {x: 0.7, y: 3.4, w: 8.6, fontSize: 16, bold: true, color: COLORS.agent});
addBullets(slide, ["内网知识库 (向量数据库)", "API网关 (统一查询入口)", "消息队列 (变更事件)"], 0.7, 3.7, 8.6, 14, COLORS.agent);

// Meeting Analysis
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "需求会议纪要AI分析", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.6, COLORS.primary);
addTextBox(slide, "流程：需求会议 → 录音转文字 → AI结合应用数据 → 生成建议 → 人类监督", {x: 0.7, y: 1.4, w: 8.6, fontSize: 14, color: COLORS.text});

addCard(slide, 0.5, 2.0, 9, 1.2, COLORS.agent);
addTextBox(slide, "AI分析维度", {x: 0.7, y: 2.1, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["与现有功能的一致性", "ROI影响估算", "技术可行性评估", "依赖关系分析"], 0.7, 2.4, 8.6, 13, COLORS.agent);

addCard(slide, 0.5, 3.4, 9, 1.2, COLORS.agent);
addTextBox(slide, "AI输出示例（JSON格式）", {x: 0.7, y: 3.5, w: 8.6, fontSize: 13, bold: true, color: COLORS.agent});
addBullets(slide, ["会议ID：REQ-2025-0228", "拟变更：新增批量导出功能", "一致性：与现有导出模块风格一致", "ROI：预计提升效率30%", "技术可行性：中等难度，可复用组件"], 0.7, 3.8, 8.6, 12, COLORS.agent);

addCard(slide, 0.5, 4.8, 9, 0.6, COLORS.roleA);
addTextBox(slide, "人类监督：审查AI分析结果，做最终决策", {x: 0.7, y: 4.9, w: 8.6, fontSize: 14, color: COLORS.roleA});

// User Interaction
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "用户交互AI分析", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

const sources = ["操作日志", "反馈工单", "埋点数据", "客服记录"];
sources.forEach((source, i) => {
  addCard(slide, 0.5 + i * 2.2, 1.2, 2.1, 0.5, COLORS.agent);
  addTextBox(slide, source, {x: 0.5 + i * 2.2 + 0.1, y: 1.3, w: 1.9, fontSize: 14, color: COLORS.agent, align: 'center', valign: 'middle'});
});

addCard(slide, 0.5, 2.0, 9, 1.2, COLORS.agent);
addTextBox(slide, "AI分析任务", {x: 0.7, y: 2.1, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["识别痛点模式", "发现重复需求", "评估系统可用性", "生成优化建议"], 0.7, 2.4, 8.6, 13, COLORS.agent);

addCard(slide, 0.5, 3.4, 9, 1.8, COLORS.agent);
addTextBox(slide, "AI输出示例（JSON格式）", {x: 0.7, y: 3.5, w: 8.6, fontSize: 13, bold: true, color: COLORS.agent});
addBullets(slide, ["痛点：导出功能频繁使用，性能瓶颈", "重复需求：批量操作请求多", "建议：增加导出缓存，优化搜索索引"], 0.7, 3.8, 8.6, 12, COLORS.agent);

// EAM Judgment
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "EAM统一合理性判断", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.5, COLORS.eam);
addTextBox(slide, "企业架构管理器 (EAM) 职责", {x: 0.7, y: 1.3, w: 8.6, fontSize: 16, bold: true, color: COLORS.eam});

slide.addTable([
  [{text: '判断维度', options: {fill: {color: COLORS.eam}, color: 'FFFFFF', bold: true}}, {text: '检查项', options: {fill: {color: COLORS.eam}, color: 'FFFFFF', bold: true}}, {text: '判断标准', options: {fill: {color: COLORS.eam}, color: 'FFFFFF', bold: true}}],
  ['业务合理性', '流程一致性、数据流向、业务规则', '符合企业业务标准'],
  ['数据合理性', '数据模型、数据质量、数据安全', '符合数据治理规范'],
  ['技术合理性', '架构合规性、技术栈一致性、性能指标', '符合技术路线图']
], {x: 0.5, y: 1.9, w: 9, border: {pt: 1, color: 'E5E7EB'}, colW: [2.5, 4, 2.5]});

addCard(slide, 0.5, 3.7, 9, 0.5, COLORS.primary);
addTextBox(slide, "粗粒化标准：应用级 → 模块级 → 功能级", {x: 0.7, y: 3.8, w: 8.6, fontSize: 14, color: COLORS.text});

addCard(slide, 0.5, 4.4, 9, 0.6, COLORS.eam);
addTextBox(slide, "EAM工作流：应用信息提交 → 粗粒化处理 → 三维合理性判断 → 生成判断报告 → 分发Agent", {x: 0.7, y: 4.5, w: 8.6, fontSize: 13, color: COLORS.text});

// EAM Report
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "EAM判断报告生成", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 2.0, COLORS.agent);
addTextBox(slide, "报告格式（给应用Agent）", {x: 0.7, y: 1.3, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["应用ID：APP-001", "评估时间：2025-02-28", "业务合理性：PASS - 流程完整，符合标准", "数据合理性：WARN - 数据模型需优化索引", "技术合理性：PASS - 技术栈一致", "优化方向：建议重构导出模块，增加缓存层", "优先级：HIGH"], 0.7, 1.6, 8.6, 12, COLORS.agent);

addCard(slide, 0.5, 3.4, 9, 0.6, COLORS.eam);
addTextBox(slide, "分发机制：消息队列推送到对应应用Agent，Agent订阅EAM事件", {x: 0.7, y: 3.5, w: 8.6, fontSize: 13, color: COLORS.text});

// Agent Optimization Report
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "应用Agent优化报告", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.5, COLORS.agent);
addTextBox(slide, "Agent收到EAM报告后执行", {x: 0.7, y: 1.3, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});

addCard(slide, 0.5, 1.9, 9, 1.5, COLORS.agent);
addTextBox(slide, "优化方案示例（JSON格式）", {x: 0.7, y: 2.0, w: 8.6, fontSize: 13, bold: true, color: COLORS.agent});
addBullets(slide, ["任务ID：OPT-001，类型：重构，优先级：P0，预计：2天", "任务ID：OPT-002，类型：性能，优先级：P1，预计：1天", "任务ID：OPT-003，类型：安全，优先级：P1，预计：0.5天", "总预计：3.5天", "预期ROI：提升效率40%，年节省成本50万"], 0.7, 2.3, 8.6, 11, COLORS.agent);

addCard(slide, 0.5, 3.6, 9, 0.5, COLORS.agent);
addTextBox(slide, "输出执行脚本：CLI命令集 + SQL变更脚本 + 配置文件diff", {x: 0.7, y: 3.7, w: 8.6, fontSize: 13, color: COLORS.text});

// CLI Application
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "AI Agent CLI应用", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.1, 9, 0.4, COLORS.agent);
addTextBox(slide, "页面部分CLI替换", {x: 0.7, y: 1.2, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});

slide.addTable([
  [{text: '原页面操作', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: 'CLI命令', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: '说明', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}],
  ["打开列表页", "app list --filter status=active", "查询应用列表"],
  ["打开详情页", "app show APP-001", "查看应用详情"],
  ["编辑配置", "app config edit APP-001", "编辑配置"],
  ["批量操作", "app batch export --format csv", "批量导出"],
  ["状态查询", "app health check APP-001", "健康检查"]
], {x: 0.5, y: 1.6, w: 9, border: {pt: 1, color: 'E5E7EB'}, colW: [2.5, 4, 2.5]});

addCard(slide, 0.5, 4.0, 9, 1.2, COLORS.agent);
addTextBox(slide, "CLI优势", {x: 0.7, y: 4.1, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["可脚本化", "可集成CI/CD", "可远程执行", "有审计日志"], 0.7, 4.4, 8.6, 14, COLORS.agent);

// Program Sedimentation
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "程序沉淀优化", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.8, COLORS.agent);
addTextBox(slide, "当前问题", {x: 0.7, y: 1.3, w: 8.6, fontSize: 14, bold: true, color: COLORS.agent});
addBullets(slide, ["代码重复造轮子", "知识散落各处", "最佳实践不统一"], 0.7, 1.6, 8.6, 13, COLORS.agent);

addCard(slide, 0.5, 2.2, 9, 0.4, COLORS.primary);
addTextBox(slide, "优化方向", {x: 0.7, y: 2.3, w: 8.6, fontSize: 14, bold: true, color: COLORS.primary});

slide.addTable([
  [{text: '类型', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: 'AI作用', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}, {text: '沉淀形式', options: {fill: {color: COLORS.agent}, color: 'FFFFFF', bold: true}}],
  ['通用组件', '识别可复用代码', '组件库 (私有npm)'],
  ['最佳实践', '提取模式', '模式文档 (JSON)'],
  ['业务规则', '抽象规则', '规则引擎配置'],
  ['数据模型', '标准化', 'Schema模板库']
], {x: 0.5, y: 2.7, w: 9, border: {pt: 1, color: 'E5E7EB'}, colW: [2, 3, 4]});

addCard(slide, 0.5, 4.2, 9, 0.8, COLORS.agent);
addTextBox(slide, "AI优化流程", {x: 0.7, y: 4.3, w: 8.6, fontSize: 13, color: COLORS.text});
addTextBox(slide, "代码库扫描 → 识别重复模式 → 提取组件 → 生成合并建议 → 人类确认", {x: 0.7, y: 4.5, w: 8.6, fontSize: 13, color: COLORS.text});

// B Role Long-term Plan
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "B角色长期方案", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.1, 9, 0.4, COLORS.roleB);
addTextBox(slide, "B负责：长期技术演进方案", {x: 0.7, y: 1.2, w: 8.6, fontSize: 14, bold: true, color: COLORS.roleB});

const roadmap = [
  {level: "当前", items: ["单体应用", "MySQL", "Redis", "JSP", "简单调用"]},
  {level: "中期", items: ["微服务化", "PostgreSQL", "多级缓存", "React", "Agent编排"]},
  {level: "长期", items: ["云原生+Serverless", "分库分表", "智能缓存", "Next.js", "自建Agent生态"]}
];

const phaseX = [0.5, 3.5, 6.5];
roadmap.forEach((phase, i) => {
  addCard(slide, phaseX[i], 1.6, 2.9, 2.2, COLORS.roleB);
  addTextBox(slide, phase.level, {x: phaseX[i] + 0.2, y: 1.8, w: 2.5, fontSize: 16, bold: true, color: COLORS.roleB});
  addBullets(slide, [
    phase.items[0],
    phase.items[1],
    phase.items[2],
    phase.items[3],
    phase.items[4]
  ], phaseX[i] + 0.2, 2.1, 2.5, 11, COLORS.roleB);
});

addCard(slide, 0.5, 4.0, 9, 0.6, COLORS.roleB);
addTextBox(slide, "方案产出：分阶段实施计划、每阶段ROI评估、风险点识别、回退方案", {x: 0.7, y: 4.1, w: 8.6, fontSize: 13, color: COLORS.text});

// Human-AI Collaboration
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "人机协同工作流", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

const workflowSteps = [
  {num: "1", text: "应用系统信息聚合 (自动化)", color: COLORS.agent},
  {num: "2", text: "需求会议/用户交互记录", color: COLORS.text},
  {num: "3", text: "AI分析+建议生成", color: COLORS.agent},
  {num: "4", text: "人类监督决策 (A/B各司其职)", color: COLORS.roleA},
  {num: "5", text: "EAM统一合理性判断", color: COLORS.eam},
  {num: "6", text: "分发应用Agent (生成优化报告)", color: COLORS.agent},
  {num: "7", text: "人类监督执行", color: COLORS.roleA},
  {num: "8", text: "CLI操作/沉淀优化 (渐进替换)", color: COLORS.agent},
  {num: "9", text: "循环反馈", color: COLORS.primary}
];

workflowSteps.forEach((step, i) => {
  const stepY = 1.1 + i * 0.43;
  addCard(slide, 0.5, stepY, 9, 0.35, step.color);
  addTextBox(slide, step.num + ". " + step.text, {x: 0.7, y: stepY + 0.05, w: 8.6, fontSize: 12, color: COLORS.text});
});

addCard(slide, 0.5, 5.1, 9, 0.5, COLORS.primary);
addTextBox(slide, "关键协同点：AI提供数据支持，人类做决策；AI生成方案，人类评估可行；AI执行操作，人类确认结果", {x: 0.7, y: 5.2, w: 8.6, fontSize: 12, color: COLORS.text});

// Implementation Path
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "实施路径", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

const phases = [
  {name: "阶段1：基础设施", time: "1-2月", tasks: ["建立信息聚合机制", "构建AI可访问接口", "部署EAM系统"], color: COLORS.primary},
  {name: "阶段2：试点应用", time: "3-4月", tasks: ["选择2-3个应用试点", "验证AB角色协作", "测试AI分析效果"], color: COLORS.agent},
  {name: "阶段3：全面推广", time: "5-8月", tasks: ["覆盖全部应用", "CLI逐步替换页面", "程序沉淀优化"], color: COLORS.roleB},
  {name: "阶段4：持续优化", time: "持续", tasks: ["收集反馈", "调整EAM规则", "优化Agent能力"], color: COLORS.eam}
];

phases.forEach((phase, i) => {
  addCard(slide, phaseX[i], 1.1, 2.9, 2.0, phase.color);
  addTextBox(slide, phase.name + " (" + phase.time + ")", {x: phaseX[i] + 0.2, y: 1.3, w: 2.5, fontSize: 13, bold: true, color: phase.color});
  addBullets(slide, phase.tasks, phaseX[i] + 0.2, 1.6, 2.5, 11, phase.color);
});

// Expected Benefits
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };
addTextBox(slide, "预期收益", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

slide.addTable([
  [{text: '收益类型', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '预期提升', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: '说明', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}],
  ["决策效率", "50%", "AI数据分析 vs 人工分析"],
  ["优化准确性", "40%", "EAM统一标准 vs 个人经验"],
  ["重复工作减少", "60%", "CLI自动化 vs 页面操作"],
  ["知识沉淀", "80%", "程序沉淀 vs 散落各处"],
  ["整体ROI", "3-6个月回本", "综合效率提升"]
], {x: 0.5, y: 1.0, w: 9, border: {pt: 1, color: 'E5E7EB'}, colW: [2.5, 1.5, 5]});

addCard(slide, 0.5, 3.8, 9, 0.6, COLORS.agent);
addTextBox(slide, "核心收益：AI驱动优化，人机协同增效，程序沉淀积累，持续迭代提升", {x: 0.7, y: 3.9, w: 8.6, fontSize: 14, color: COLORS.text});

// Closing
slide = pres.addSlide();
slide.background = { color: 'EFF6FF' };
addTextBox(slide, "以应用为中心，AI驱动优化", {x: 1, y: 2.0, w: 8, fontSize: 36, bold: true, color: COLORS.primary});
addRect(slide, 3.5, 3.5, 0.08, 0.1, COLORS.agent);
addTextBox(slide, "Q & A", {x: 3.5, y: 3.7, w: 3, fontSize: 28, color: COLORS.lightText});

// Save
pres.writeFile({ fileName: "d:/workspace/document/企业应用系统AI优化-v2.pptx" });
