const pptxgen = require("pptxgenjs");

// Create presentation
let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'AI Training';
pres.title = 'AI技术入门培训';

// Color palette - Education Clear (high contrast)
const COLORS = {
  primary: '1E3A8A',    // Deep blue for titles
  secondary: 'F97316',  // Orange for accents
  background: 'FFFFFF', // White background
  text: '1F2937',       // Dark gray text
  lightText: '6B7280',  // Lighter gray for secondary text
  cardBg: 'F3F4F6',     // Light gray for cards
  success: '10B981',    // Green for correct answers
  error: 'EF4444'       // Red for incorrect answers
};

// Common text styles
const styles = {
  title: { fontSize: 40, bold: true, color: COLORS.primary, fontFace: 'Arial' },
  subtitle: { fontSize: 24, color: COLORS.lightText, fontFace: 'Arial' },
  sectionTitle: { fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial' },
  body: { fontSize: 16, color: COLORS.text, fontFace: 'Arial' },
  small: { fontSize: 14, color: COLORS.lightText, fontFace: 'Arial' },
  highlight: { fontSize: 18, bold: true, color: COLORS.secondary, fontFace: 'Arial' }
};

// Helper function to add colored rectangle
function addRect(slide, x, y, w, h, color) {
  return slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color },
    line: { type: 'none' }
  });
}

// Helper function to add card with accent
function addCard(slide, x, y, w, h, accentColor = COLORS.primary) {
  // Main card
  addRect(slide, x, y, w, h, 'FFFFFF');
  // Accent bar
  addRect(slide, x, y, 0.08, h, accentColor);
  // Shadow effect with gray border
  addRect(slide, x, y + h, w, 0.02, 'E5E7EB');
}

// Helper function to add bullet points
function addBullets(slide, items, x, y, w, fontSize = 16, bulletColor = COLORS.primary) {
  return slide.addText(items.map(item => ({
    text: item,
    options: { bullet: true, breakLine: true, fontSize, color: COLORS.text, bullet: { color: bulletColor } }
  })), { x, y, w, margin: 0 });
}

// ============================================
// Slide 1: Cover
// ============================================
let slide = pres.addSlide();
slide.background = { color: 'EFF6FF' }; // Light blue background

// Add large title
slide.addText("AI技术入门培训", {
  x: 1, y: 1.8, w: 8, h: 1,
  fontSize: 48, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

slide.addText("从发展史到前沿原理", {
  x: 1, y: 2.6, w: 8, h: 0.6,
  fontSize: 28, color: COLORS.lightText, fontFace: 'Arial'
});

// Add decorative shapes
addRect(slide, 1, 4.2, 3, 0.1, COLORS.primary);
addRect(slide, 1, 4.2, 0.5, 0.1, COLORS.secondary);

slide.addText("2026年度培训", {
  x: 1, y: 4.5, w: 3, h: 0.4,
  fontSize: 14, color: COLORS.lightText, fontFace: 'Arial'
});

// ============================================
// Slide 2: Table of Contents
// ============================================
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("培训内容", {
  x: 0.5, y: 0.4, w: 9, h: 0.6,
  fontSize: 36, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

const topics = [
  "01 AI发展史",
  "02 大语言模型发展史",
  "03 LLM基本原理",
  "04 温度概念",
  "05 扩散模型",
  "06 随机鹦鹉论争",
  "07 OpenAI协议",
  "08 AI Agent基本原理",
  "09 RAG基本原理"
];

topics.forEach((topic, i) => {
  addCard(slide, 0.5, 1 + i * 0.5, 9, 0.42, COLORS.primary);
  slide.addText(topic, {
    x: 0.7, y: 1 + i * 0.5, w: 8.5, h: 0.42,
    fontSize: 18, bold: true, color: COLORS.text, fontFace: 'Arial', valign: 'middle'
  });
});

// ============================================
// Theme 1: AI History
// ============================================

// Slide 3: AI History - Early Milestones
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 01：AI发展史", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.primary);
slide.addText("早期里程碑", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

// Milestone cards
const milestones = [
  { year: '1950', title: '图灵测试', desc: '为机器智能提供可操作的判定标准' },
  { year: '1956', title: '达特茅斯会议', desc: '"人工智能"术语正式提出，学科诞生' },
  { year: '70-80年代', title: '专家系统时代', desc: '在特定领域取得商业成功' }
];

milestones.forEach((m, i) => {
  const cardX = 0.5 + i * 3.17;
  addCard(slide, cardX, 1.8, 3, 2.5, COLORS.secondary);
  slide.addText(m.year, {
    x: cardX + 0.2, y: 2.0, w: 2.6, h: 0.4,
    fontSize: 28, bold: true, color: COLORS.secondary, fontFace: 'Arial'
  });
  slide.addText(m.title, {
    x: cardX + 0.2, y: 2.5, w: 2.6, h: 0.4,
    fontSize: 16, bold: true, color: COLORS.text, fontFace: 'Arial'
  });
  slide.addText(m.desc, {
    x: cardX + 0.2, y: 3.0, w: 2.6, h: 1.0,
    fontSize: 14, color: COLORS.lightText, fontFace: 'Arial'
  });
});

// Slide 4: AI History - Breakthrough Moment
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 01：AI发展史", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.primary);
slide.addText("突破时刻", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

// Highlight card
addCard(slide, 1, 1.8, 8, 2.8, COLORS.primary);
slide.addText("1997年：IBM深蓝击败国际象棋冠军", {
  x: 1.3, y: 2.1, w: 7.4, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});
slide.addText("卡斯帕罗夫（世界冠军）败给计算机", {
  x: 1.3, y: 2.8, w: 7.4, h: 0.4,
  fontSize: 20, color: COLORS.text, fontFace: 'Arial'
});
slide.addText("证明：计算机在特定领域可以超越人类", {
  x: 1.3, y: 3.4, w: 7.4, h: 0.4,
  fontSize: 18, color: COLORS.lightText, fontFace: 'Arial'
});

// Slide 5: AI History - Trends
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 01：AI发展史", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.primary);
slide.addText("发展趋势", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

// Trend comparison
addCard(slide, 0.5, 1.8, 4.2, 3, COLORS.lightText);
slide.addText("过去", {
  x: 0.7, y: 2.0, w: 3.8, h: 0.5,
  fontSize: 22, bold: true, color: COLORS.lightText, fontFace: 'Arial'
});
slide.addText([
  { text: "• 通用AI", options: { breakLine: true, fontSize: 16 } },
  { text: "• 追求创造全能智能", options: { breakLine: true, fontSize: 16 } },
  { text: "• 规则驱动", options: { breakLine: true, fontSize: 16 } }
], { x: 0.7, y: 2.6, w: 3.8, margin: 0 });

addCard(slide, 5.3, 1.8, 4.2, 3, COLORS.success);
slide.addText("现在", {
  x: 5.5, y: 2.0, w: 3.8, h: 0.5,
  fontSize: 22, bold: true, color: COLORS.success, fontFace: 'Arial'
});
slide.addText([
  { text: "• 专用AI", options: { breakLine: true, fontSize: 16 } },
  { text: "• 解决特定领域问题", options: { breakLine: true, fontSize: 16 } },
  { text: "• 数据驱动", options: { breakLine: true, fontSize: 16 } }
], { x: 5.5, y: 2.6, w: 3.8, margin: 0 });

// ============================================
// Theme 2: LLM History
// ============================================

// Slide 6: LLM History - Transformer Breakthrough
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 02：大语言模型发展史", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.secondary);
slide.addText("架构突破", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.8, 1.8, 8.4, 2.5, COLORS.secondary);
slide.addText("2017年：Transformer架构问世", {
  x: 1.0, y: 2.1, w: 8, h: 0.5,
  fontSize: 26, bold: true, color: COLORS.secondary, fontFace: 'Arial'
});
slide.addText("论文：《Attention Is All You Need》", {
  x: 1.0, y: 2.8, w: 8, h: 0.4,
  fontSize: 18, color: COLORS.text, fontFace: 'Arial'
});
slide.addText("Google发布，彻底改变了NLP领域", {
  x: 1.0, y: 3.4, w: 8, h: 0.4,
  fontSize: 16, color: COLORS.lightText, fontFace: 'Arial'
});

addBullets(slide, [
  "引入自注意力机制",
  "并行处理能力大幅提升",
  "为后续GPT系列奠定基础"
], 0.8, 4.5, 8.4);

// Slide 7: LLM History - GPT Evolution
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 02：大语言模型发展史", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.secondary);
slide.addText("GPT系列演进", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

const gptModels = [
  { year: '2018', name: 'GPT-1', params: '1.17亿' },
  { year: '2019', name: 'GPT-2', params: '15亿' },
  { year: '2020', name: 'GPT-3', params: '1750亿' },
  { year: '2023', name: 'GPT-4', params: '万亿级' }
];

gptModels.forEach((gpt, i) => {
  const cardX = 0.5 + i * 2.35;
  addCard(slide, cardX, 1.8, 2.25, 2.2, COLORS.primary);
  slide.addText(gpt.year, {
    x: cardX + 0.15, y: 2.0, w: 1.95, h: 0.4,
    fontSize: 16, color: COLORS.lightText, fontFace: 'Arial'
  });
  slide.addText(gpt.name, {
    x: cardX + 0.15, y: 2.4, w: 1.95, h: 0.4,
    fontSize: 22, bold: true, color: COLORS.primary, fontFace: 'Arial'
  });
  slide.addText(gpt.params + ' 参数', {
    x: cardX + 0.15, y: 2.8, w: 1.95, h: 0.4,
    fontSize: 14, color: COLORS.text, fontFace: 'Arial'
  });
});

addBullets(slide, [
  "参数量呈指数级增长",
  "能力随之大幅提升",
  "从简单文本到复杂推理"
], 0.5, 4.3, 9);

// Slide 8: LLM History - Open Source & Multimodal
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 02：大语言模型发展史", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.secondary);
slide.addText("开源与多模态", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 4.2, 2.8, COLORS.primary);
slide.addText("开源生态", {
  x: 0.7, y: 2.1, w: 3.8, h: 0.4,
  fontSize: 22, bold: true, color: COLORS.primary, fontFace: 'Arial'
});
addBullets(slide, [
  "LLaMA (Meta)",
  "Falcon",
  "Mistral",
  "更多开源模型涌现"
], 0.7, 2.6, 3.8, 15);

addCard(slide, 5.3, 1.8, 4.2, 2.8, COLORS.secondary);
slide.addText("多模态演进", {
  x: 5.5, y: 2.1, w: 3.8, h: 0.4,
  fontSize: 22, bold: true, color: COLORS.secondary, fontFace: 'Arial'
});
addBullets(slide, [
  "文本 → 图像",
  "图像 → 视频",
  "多模态 → 具身智能"
], 5.5, 2.6, 3.8, 15);

// ============================================
// Theme 3: LLM Principles
// ============================================

// Slide 9: LLM Principles - Next Token Prediction
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 03：LLM基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("核心原理：下一个词预测", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 2.2, COLORS.success);
slide.addText("用'接龙游戏'类比", {
  x: 0.7, y: 2.1, w: 8.6, h: 0.5,
  fontSize: 24, bold: true, color: COLORS.success, fontFace: 'Arial'
});
slide.addText([
  { text: "• 模型每次预测", options: { fontSize: 18, breakLine: true } },
  { text: "  下一个最可能出现的词", options: { fontSize: 18, color: COLORS.primary, bold: true, breakLine: true } },
  { text: "• 预测结果作为", options: { fontSize: 18, breakLine: true } },
  { text: "  下一轮的输入", options: { fontSize: 18, color: COLORS.primary, bold: true, breakLine: true } }
], { x: 0.7, y: 2.8, w: 8.6, margin: 0 });

// Example chain
slide.addText("示例：", {
  x: 0.5, y: 4.3, w: 1, h: 0.3,
  fontSize: 16, color: COLORS.lightText, fontFace: 'Arial'
});
slide.addText([
  { text: "今天天气", options: { fontSize: 20, color: COLORS.text } },
  { text: "真", options: { fontSize: 20, color: COLORS.primary, bold: true } },
  { text: "不错", options: { fontSize: 20, color: COLORS.primary, bold: true } },
  { text: "……", options: { fontSize: 20, color: COLORS.lightText } }
], { x: 1.5, y: 4.3, w: 8, h: 0.5 });

// Slide 10: LLM Principles - What is Token
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 03：LLM基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("Token是什么？", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 1.5, COLORS.success);
slide.addText("文本被拆分成小块，称为Token", {
  x: 0.7, y: 2.0, w: 8.6, h: 0.5,
  fontSize: 20, color: COLORS.success, fontFace: 'Arial'
});

addBullets(slide, [
  "英文：单词 / 子词",
  "中文：汉字 / 词语",
  "每个Token转换成数字向量"
], 0.5, 3.5, 9, 18);

// Token visualization
const tokens = [
  "人", "工", "智", "能"
];
tokens.forEach((token, i) => {
  addCard(slide, 0.5 + i * 2.27, 4.3, 2.2, 0.6, COLORS.primary);
  slide.addText(token, {
    x: 0.5 + i * 2.27 + 0.7, y: 4.3, w: 0.8, h: 0.6,
    fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial', align: 'center', valign: 'middle'
  });
});

// Slide 11: LLM Principles - Decoder-only Architecture
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 03：LLM基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("Decoder-only架构", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 2.5, COLORS.primary);
slide.addText("当前主流架构", {
  x: 0.7, y: 2.1, w: 8.6, h: 0.4,
  fontSize: 20, bold: true, color: COLORS.primary, fontFace: 'Arial'
});
addBullets(slide, [
  "只能用前面的词预测后面的词",
  "像我们阅读：从左到右，不能'偷看'后面",
  "使用因果掩码防止作弊"
], 0.7, 2.7, 8.6, 17);

addCard(slide, 0.5, 4.5, 9, 0.8, COLORS.lightText);
slide.addText("类比：考试时只能做前面的题，不能翻看后面的答案", {
  x: 0.7, y: 4.5, w: 8.6, h: 0.8,
  fontSize: 18, color: COLORS.text, fontFace: 'Arial', align: 'center', valign: 'middle'
});

// Slide 12: LLM Principles - Transformer Components
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 03：LLM基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("Transformer核心组件", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

const components = [
  { name: '多头自注意力', desc: '理解词语之间的关系', icon: '🔍' },
  { name: '位置编码', desc: '记住词语的顺序', icon: '📍' },
  { name: '前馈网络', desc: '处理和理解信息', icon: '🧠' }
];

components.forEach((comp, i) => {
  const cardX = 0.5 + i * 3;
  addCard(slide, cardX, 1.8, 2.9, 2.8, COLORS.secondary);
  slide.addText(comp.icon, {
    x: cardX + 1.2, y: 2.0, w: 0.5, h: 0.5,
    fontSize: 36, align: 'center'
  });
  slide.addText(comp.name, {
    x: cardX + 0.2, y: 2.6, w: 2.5, h: 0.5,
    fontSize: 18, bold: true, color: COLORS.secondary, fontFace: 'Arial', align: 'center'
  });
  slide.addText(comp.desc, {
    x: cardX + 0.2, y: 3.2, w: 2.5, h: 1.0,
    fontSize: 14, color: COLORS.lightText, fontFace: 'Arial', align: 'center'
  });
});

// Slide 13: LLM Principles - Pre-training + Fine-tuning
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 03：LLM基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("预训练 + 微调", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 4.2, 2.8, COLORS.primary);
slide.addText("预训练", {
  x: 0.7, y: 2.1, w: 3.8, h: 0.4,
  fontSize: 24, bold: true, color: COLORS.primary, fontFace: 'Arial'
});
slide.addText("大量文本广泛学习", {
  x: 0.7, y: 2.6, w: 3.8, h: 0.4,
  fontSize: 16, color: COLORS.text, fontFace: 'Arial'
});
slide.addText("📚 像'读万卷书'", {
  x: 0.7, y: 3.2, w: 3.8, h: 0.5,
  fontSize: 28, align: 'center'
});
slide.addText("奠定基础能力", {
  x: 0.7, y: 3.8, w: 3.8, h: 0.4,
  fontSize: 14, color: COLORS.lightText, fontFace: 'Arial'
});

addCard(slide, 5.3, 1.8, 4.2, 2.8, COLORS.secondary);
slide.addText("微调", {
  x: 5.5, y: 2.1, w: 3.8, h: 0.4,
  fontSize: 24, bold: true, color: COLORS.secondary, fontFace: 'Arial'
});
slide.addText("特定任务专业训练", {
  x: 5.5, y: 2.6, w: 3.8, h: 0.4,
  fontSize: 16, color: COLORS.text, fontFace: 'Arial'
});
slide.addText("🎓 像'参加补习班'", {
  x: 5.5, y: 3.2, w: 3.8, h: 0.5,
  fontSize: 28, align: 'center'
});
slide.addText("掌握特定技能", {
  x: 5.5, y: 3.8, w: 3.8, h: 0.4,
  fontSize: 14, color: COLORS.lightText, fontFace: 'Arial'
});

// ============================================
// Theme 4: Temperature
// ============================================

// Slide 14: Temperature Concept
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 04：温度概念", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.secondary);
slide.addText("温度参数是什么？", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 2, COLORS.primary);
slide.addText("控制输出的随机性", {
  x: 0.7, y: 2.1, w: 8.6, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});
slide.addText("范围：0 ~ 2", {
  x: 0.7, y: 2.7, w: 8.6, h: 0.4,
  fontSize: 20, color: COLORS.lightText, fontFace: 'Arial'
});

addBullets(slide, [
  "原理：调整预测词的概率分布",
  "低温度 = 保守（确定性高）",
  "高温度 = 冒险（随机性强）"
], 0.5, 4.1, 9);

// Slide 15: Temperature Application
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 04：温度概念", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.secondary);
slide.addText("温度应用场景", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

// Temperature table
slide.addTable([
  [{ text: '温度值', options: { fill: { color: COLORS.primary }, color: 'FFFFFF', bold: true } },
   { text: '特点', options: { fill: { color: COLORS.primary }, color: 'FFFFFF', bold: true } },
   { text: '适用场景', options: { fill: { color: COLORS.primary }, color: 'FFFFFF', bold: true } }],
  ['0 ~ 0.3', '保守，选最可能的词', '代码、数学计算'],
  ['0.4 ~ 0.7', '平衡', '事实问答'],
  ['0.8 ~ 1.5', '冒险，尝试多样表达', '创意写作、营销文案']
], {
  x: 0.5, y: 1.8, w: 9, h: 2.5,
  border: { pt: 1, color: 'E5E7EB' },
  colW: [2, 3, 4]
});

addCard(slide, 0.5, 4.5, 9, 0.7, COLORS.secondary);
slide.addText("💡 类比：低温=保守厨师只点热门菜，高温=冒险厨师愿意尝试各种菜式", {
  x: 0.7, y: 4.5, w: 8.6, h: 0.7,
  fontSize: 16, color: COLORS.text, fontFace: 'Arial', valign: 'middle'
});

// ============================================
// Theme 5: Diffusion Model
// ============================================

// Slide 16: Diffusion Model Principle
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 05：扩散模型", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("核心原理", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 1.5, COLORS.success);
slide.addText("核心思想：", {
  x: 0.7, y: 2.0, w: 1.5, h: 0.4,
  fontSize: 18, color: COLORS.text, fontFace: 'Arial'
});
slide.addText('"先加噪，再去噪"', {
  x: 2.2, y: 1.9, w: 7.3, h: 0.6,
  fontSize: 28, bold: true, color: COLORS.success, fontFace: 'Arial'
});

// Process visualization
addCard(slide, 0.5, 3.5, 2.5, 1.8, COLORS.lightText);
slide.addText("前向扩散", {
  x: 0.7, y: 3.7, w: 2.1, h: 0.4,
  fontSize: 18, bold: true, color: COLORS.lightText, fontFace: 'Arial'
});
slide.addText([
  { text: "清晰图片", options: { fontSize: 14, breakLine: true } },
  { text: "↓", options: { fontSize: 20, align: 'center', breakLine: true } },
  { text: "加噪声", options: { fontSize: 14, breakLine: true } },
  { text: "↓", options: { fontSize: 20, align: 'center', breakLine: true } },
  { text: "完全模糊", options: { fontSize: 14 } }
], { x: 0.7, y: 4.2, w: 2.1, margin: 0 });

slide.addText("➡", {
  x: 3.1, y: 4.3, w: 0.8, h: 0.4,
  fontSize: 36, color: COLORS.primary, align: 'center'
});

addCard(slide, 4.2, 3.5, 2.5, 1.8, COLORS.success);
slide.addText("逆向扩散", {
  x: 4.4, y: 3.7, w: 2.1, h: 0.4,
  fontSize: 18, bold: true, color: COLORS.success, fontFace: 'Arial'
});
slide.addText([
  { text: "从噪声", options: { fontSize: 14, breakLine: true } },
  { text: "↓", options: { fontSize: 20, align: 'center', breakLine: true } },
  { text: "逐步恢复", options: { fontSize: 14, breakLine: true } },
  { text: "↓", options: { fontSize: 20, align: 'center', breakLine: true } },
  { text: "清晰图片", options: { fontSize: 14 } }
], { x: 4.4, y: 4.2, w: 2.1, margin: 0 });

// Slide 17: Diffusion Model Application
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 05：扩散模型", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("应用与类比", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 4.2, 2.5, COLORS.success);
slide.addText("主要应用", {
  x: 0.7, y: 2.1, w: 3.8, h: 0.4,
  fontSize: 22, bold: true, color: COLORS.success, fontFace: 'Arial'
});
addBullets(slide, [
  "Stable Diffusion",
  "DALL-E 2",
  "Midjourney",
  "AI绘画、图像生成"
], 0.7, 2.6, 3.8, 16);

addCard(slide, 5.3, 1.8, 4.2, 2.5, COLORS.secondary);
slide.addText("类比理解", {
  x: 5.5, y: 2.1, w: 3.8, h: 0.4,
  fontSize: 22, bold: true, color: COLORS.secondary, fontFace: 'Arial'
});
slide.addText("🖼️ 像'恢复老照片'", {
  x: 5.5, y: 2.6, w: 3.8, h: 0.6,
  fontSize: 28, align: 'center'
});
slide.addText([
  { text: "一张被反复涂抹的", options: { fontSize: 14, breakLine: true } },
  { text: "模糊老照片", options: { fontSize: 14, color: COLORS.primary, bold: true, breakLine: true } },
  { text: "→ 逐步恢复清晰", options: { fontSize: 14, breakLine: true } }
], { x: 5.5, y: 3.4, w: 3.8, margin: 0 });

// ============================================
// Theme 6: Stochastic Parrots
// ============================================

// Slide 18: Stochastic Parrots Concept
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 06：随机鹦鹉论争", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.lightText);
slide.addText("什么是'随机鹦鹉'？", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 2.5, COLORS.lightText);
slide.addText("核心观点", {
  x: 0.7, y: 2.1, w: 8.6, h: 0.4,
  fontSize: 22, bold: true, color: COLORS.lightText, fontFace: 'Arial'
});
addBullets(slide, [
  "LLM只是统计模式匹配器",
  "没有真正理解",
  "像鹦鹉学舌，只是重复训练数据的模式"
], 0.7, 2.6, 8.6, 17);

addCard(slide, 0.5, 4.5, 9, 0.8, COLORS.error);
slide.addText("🦜 批评者认为：LLM只是'鹦鹉学舌'，没有真正的语言理解能力", {
  x: 0.7, y: 4.5, w: 8.6, h: 0.8,
  fontSize: 16, color: COLORS.error, fontFace: 'Arial', valign: 'middle'
});

// Slide 19: Debate Evolution
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 06：随机鹦鹉论争", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.lightText);
slide.addText("争论的演变", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

const debatePoints = [
  { year: '2021', text: '质疑声高涨' },
  { year: '2024', text: '研究证明LLM具备复杂推理能力' },
  { year: '2025', text: '共识：LLM超越了简单模仿' }
];

debatePoints.forEach((point, i) => {
  const cardX = 0.5 + i * 3;
  addCard(slide, cardX, 1.8, 2.9, 2.2, COLORS.primary);
  slide.addText(point.year, {
    x: cardX + 0.2, y: 2.0, w: 2.5, h: 0.5,
    fontSize: 24, bold: true, color: COLORS.primary, fontFace: 'Arial'
  });
  slide.addText(point.text, {
    x: cardX + 0.2, y: 2.6, w: 2.5, h: 1.0,
    fontSize: 14, color: COLORS.text, fontFace: 'Arial'
  });
});

addCard(slide, 0.5, 4.2, 9, 1.1, COLORS.success);
slide.addText("💡 当前看法：但'理解'的本质仍在讨论中", {
  x: 0.7, y: 4.4, w: 8.6, h: 0.7,
  fontSize: 18, color: COLORS.success, fontFace: 'Arial', valign: 'middle'
});

// ============================================
// Theme 7: OpenAI Agreement
// ============================================

// Slide 20: OpenAI Agreement
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 07：OpenAI协议", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

const openaiEvents = [
  { date: '2024年1月', title: '政策更新', desc: '移除禁止军事/战争用途条款', color: COLORS.error },
  { date: '2024年3月', title: 'MCP协议', desc: '支持标准化AI工具生态', color: COLORS.success },
  { date: '2024年7月9日', title: '终止对华API', desc: '停止对中国地区提供API服务', color: COLORS.secondary }
];

openaiEvents.forEach((event, i) => {
  const cardX = 0.5 + i * 3;
  addCard(slide, cardX, 1.8, 2.9, 2.8, event.color);
  slide.addText(event.date, {
    x: cardX + 0.2, y: 2.0, w: 2.5, h: 0.5,
    fontSize: 14, color: COLORS.text, fontFace: 'Arial'
  });
  slide.addText(event.title, {
    x: cardX + 0.2, y: 2.5, w: 2.5, h: 0.5,
    fontSize: 18, bold: true, color: event.color, fontFace: 'Arial'
  });
  slide.addText(event.desc, {
    x: cardX + 0.2, y: 3.1, w: 2.5, h: 1.2,
    fontSize: 13, color: COLORS.text, fontFace: 'Arial'
  });
});

addCard(slide, 0.5, 4.8, 9, 0.5, COLORS.lightText);
slide.addText("⚠️ 重要：企业使用OpenAI API需关注其政策变化", {
  x: 0.7, y: 4.8, w: 8.6, h: 0.5,
  fontSize: 16, color: COLORS.text, fontFace: 'Arial', valign: 'middle'
});

// ============================================
// Theme 8: AI Agent
// ============================================

// Slide 21: What is AI Agent
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 08：AI Agent基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("什么是AI Agent？", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 1, COLORS.success);
slide.addText("想象一个数字员工：", {
  x: 0.7, y: 2.0, w: 8.6, h: 0.6,
  fontSize: 20, color: COLORS.success, fontFace: 'Arial'
});

const agentParts = [
  { icon: '🧠', name: '大脑', desc: 'LLM（思考）' },
  { icon: '👁️', name: '感知', desc: '接收信息' },
  { icon: '🤲', name: '双手', desc: '调用工具执行' }
];

agentParts.forEach((part, i) => {
  const cardX = 0.5 + i * 3;
  addCard(slide, cardX, 3.0, 2.9, 1.8, COLORS.primary);
  slide.addText(part.icon, {
    x: cardX + 1.2, y: 3.2, w: 0.5, h: 0.5,
    fontSize: 36, align: 'center'
  });
  slide.addText(part.name, {
    x: cardX + 0.2, y: 3.8, w: 2.5, h: 0.4,
    fontSize: 18, bold: true, color: COLORS.primary, fontFace: 'Arial', align: 'center'
  });
  slide.addText(part.desc, {
    x: cardX + 0.2, y: 4.2, w: 2.5, h: 0.4,
    fontSize: 14, color: COLORS.text, fontFace: 'Arial', align: 'center'
  });
});

addCard(slide, 0.5, 5.0, 9, 0.4, COLORS.secondary);
slide.addText("🎯 与普通AI助手的区别：可以自主思考和执行复杂任务", {
  x: 0.7, y: 5.0, w: 8.6, h: 0.4,
  fontSize: 16, color: COLORS.text, fontFace: 'Arial', valign: 'middle'
});

// Slide 22: ReAct Framework
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 08：AI Agent基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.success);
slide.addText("ReAct框架", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 1, COLORS.success);
slide.addText("ReAct = Reasoning + Acting（推理 + 行动）", {
  x: 0.7, y: 2.0, w: 8.6, h: 0.6,
  fontSize: 22, color: COLORS.success, fontFace: 'Arial'
});

const reactSteps = [
  { step: '1', name: '理解目标' },
  { step: '2', name: '思考计划' },
  { step: '3', name: '调用工具' },
  { step: '4', name: '观察结果' },
  { step: '5', name: '继续或调整' }
];

reactSteps.forEach((s, i) => {
  const cardX = 0.5 + i * 1.8;
  addCard(slide, cardX, 3.0, 1.7, 1.8, COLORS.primary);
  slide.addText(s.step, {
    x: cardX + 0.6, y: 3.2, w: 0.5, h: 0.5,
    fontSize: 24, bold: true, color: COLORS.primary, fontFace: 'Arial', align: 'center'
  });
  slide.addText(s.name, {
    x: cardX + 0.1, y: 3.8, w: 1.5, h: 0.8,
    fontSize: 14, color: COLORS.text, fontFace: 'Arial', align: 'center'
  });
});

// ============================================
// Theme 9: RAG
// ============================================

// Slide 23: What is RAG
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 09：RAG基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.secondary);
slide.addText("什么是RAG？", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

addCard(slide, 0.5, 1.8, 9, 1.2, COLORS.secondary);
slide.addText("RAG = Retrieval-Augmented Generation", {
  x: 0.7, y: 2.0, w: 8.6, h: 0.5,
  fontSize: 20, color: COLORS.secondary, fontFace: 'Arial'
});
slide.addText("检索增强生成", {
  x: 0.7, y: 2.6, w: 8.6, h: 0.3,
  fontSize: 16, color: COLORS.lightText, fontFace: 'Arial'
});

addCard(slide, 0.5, 3.2, 9, 1, COLORS.success);
slide.addText("核心逻辑：先检索外部知识库，再生成回答", {
  x: 0.7, y: 3.2, w: 8.6, h: 1,
  fontSize: 20, color: COLORS.success, fontFace: 'Arial', valign: 'middle'
});

// Flow diagram
const flowSteps = ['用户提问', '检索知识', '整合提示词', '生成回答'];
flowSteps.forEach((step, i) => {
  addCard(slide, 0.5 + i * 2.25, 4.4, 2.2, 0.8, COLORS.primary);
  slide.addText(step, {
    x: 0.5 + i * 2.25 + 0.2, y: 4.4, w: 1.8, h: 0.8,
    fontSize: 14, color: COLORS.primary, fontFace: 'Arial', align: 'center', valign: 'middle'
  });
  if (i < flowSteps.length - 1) {
    slide.addText("→", {
      x: 0.5 + (i + 1) * 2.25 - 0.2, y: 4.7, w: 0.2, h: 0.2,
      fontSize: 20, color: COLORS.lightText, align: 'center'
    });
  }
});

// Slide 24: RAG Advantages
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("主题 09：RAG基本原理", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 28, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

addRect(slide, 0.5, 0.9, 1.5, 0.08, COLORS.secondary);
slide.addText("RAG的优势", {
  x: 0.5, y: 1.1, w: 9, h: 0.5,
  fontSize: 24, color: COLORS.text, fontFace: 'Arial'
});

const ragAdvantages = [
  { icon: '✅', title: '减少"幻觉"', desc: '避免乱编信息，提高准确性' },
  { icon: '🆕', title: '获取最新知识', desc: '不受模型训练时间限制' },
  { icon: '🎯', title: '专业领域应用', desc: '医疗、法律、金融等' }
];

ragAdvantages.forEach((adv, i) => {
  const cardX = 0.5 + i * 3;
  addCard(slide, cardX, 1.8, 2.9, 3.2, COLORS.success);
  slide.addText(adv.icon, {
    x: cardX + 1.2, y: 2.0, w: 0.5, h: 0.5,
    fontSize: 36, align: 'center'
  });
  slide.addText(adv.title, {
    x: cardX + 0.2, y: 2.7, w: 2.5, h: 0.5,
    fontSize: 20, bold: true, color: COLORS.success, fontFace: 'Arial', align: 'center'
  });
  slide.addText(adv.desc, {
    x: cardX + 0.2, y: 3.3, w: 2.5, h: 1.2,
    fontSize: 14, color: COLORS.text, fontFace: 'Arial', align: 'center'
  });
});

// ============================================
// Quiz Section
// ============================================

// Quiz Questions (20 questions total)
const quizQuestions = [
  // Single Choice (15 questions)
  {
    type: 'single',
    num: 1,
    question: '人工智能作为一个独立学科诞生的标志性事件是？',
    options: [
      { key: 'A', text: '1950年图灵测试' },
      { key: 'B', text: '1956年达特茅斯会议' },
      { key: 'C', text: '1997年深蓝击败卡斯帕罗夫' },
      { key: 'D', text: '2012年AlexNet获胜' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 2,
    question: '以下哪项不是Transformer架构的核心组件？',
    options: [
      { key: 'A', text: '多头自注意力机制' },
      { key: 'B', text: '卷积神经网络' },
      { key: 'C', text: '位置编码' },
      { key: 'D', text: '前馈网络' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 3,
    question: '大语言模型的核心原理是？',
    options: [
      { key: 'A', text: '图像识别' },
      { key: 'B', text: '下一个token预测' },
      { key: 'C', text: '语音识别' },
      { key: 'D', text: '数据压缩' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 4,
    question: '温度参数取值为0.2时，模型输出的特点是？',
    options: [
      { key: 'A', text: '随机性强，创意丰富' },
      { key: 'B', text: '保守，选择概率最高的词' },
      { key: 'C', text: '完全随机，无法理解' },
      { key: 'D', text: '会生成错误内容' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 5,
    question: '以下哪个场景适合使用较低的温度值（0~0.3）？',
    options: [
      { key: 'A', text: '创意写作' },
      { key: 'B', text: '营销文案' },
      { key: 'C', text: '代码编写' },
      { key: 'D', text: '故事生成' }
    ],
    answer: 'C'
  },
  {
    type: 'single',
    num: 6,
    question: '扩散模型的核心思想是？',
    options: [
      { key: 'A', text: '先编码，后解码' },
      { key: 'B', text: '先加噪，再去噪' },
      { key: 'C', text: '先分类，后生成' },
      { key: 'D', text: '先训练，后预测' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 7,
    question: '"随机鹦鹉"观点认为大语言模型？',
    options: [
      { key: 'A', text: '具备真正的理解能力' },
      { key: 'B', text: '只是统计模式匹配器' },
      { key: 'C', text: '可以取代人类智能' },
      { key: 'D', text: '没有任何实用价值' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 8,
    question: 'AI Agent与普通AI助手的主要区别是？',
    options: [
      { key: 'A', text: '价格更高' },
      { key: 'B', text: '可以自主思考和执行复杂任务' },
      { key: 'C', text: '界面更美观' },
      { key: 'D', text: '回答更快' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 9,
    question: 'RAG技术的核心逻辑是？',
    options: [
      { key: 'A', text: '先训练，后生成' },
      { key: 'B', text: '先检索，后生成' },
      { key: 'C', text: '先翻译，后生成' },
      { key: 'D', text: '先压缩，后生成' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 10,
    question: '2024年OpenAI做出的政策变化是？',
    options: [
      { key: 'A', text: '增加了禁止军事用途条款' },
      { key: 'B', text: '移除了禁止军事/战争用途条款' },
      { key: 'C', text: '终止所有API服务' },
      { key: 'D', text: '开源所有模型代码' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 11,
    question: '以下哪个不是ReAct框架的特点？',
    options: [
      { key: 'A', text: 'Reasoning（推理）' },
      { key: 'B', text: 'Acting（行动）' },
      { key: 'C', text: '单次对话完成任务' },
      { key: 'D', text: '工具调用与反馈循环' }
    ],
    answer: 'C'
  },
  {
    type: 'single',
    num: 12,
    question: 'RAG技术主要解决的问题是？',
    options: [
      { key: 'A', text: '提高生成速度' },
      { key: 'B', text: '减少幻觉和获取最新知识' },
      { key: 'C', text: '增加模型参数' },
      { key: 'D', text: '优化用户体验界面' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 13,
    question: 'GPT-4相比GPT-3的主要区别是？',
    options: [
      { key: 'A', text: '参数更少' },
      { key: 'B', text: '多模态能力和更强的推理能力' },
      { key: 'C', text: '只支持英文' },
      { key: 'D', text: '开源模型' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 14,
    question: '预训练+微调范式中的"微调"类似于？',
    options: [
      { key: 'A', text: '读万卷书' },
      { key: 'B', text: '参加补习班' },
      { key: 'C', text: '玩游戏' },
      { key: 'D', text: '睡觉休息' }
    ],
    answer: 'B'
  },
  {
    type: 'single',
    num: 15,
    question: '以下哪个是扩散模型的应用？',
    options: [
      { key: 'A', text: '语音识别' },
      { key: 'B', text: 'AI绘画（如Stable Diffusion）' },
      { key: 'C', text: '机器翻译' },
      { key: 'D', text: '情感分析' }
    ],
    answer: 'B'
  },
  // True/False (5 questions)
  {
    type: 'tf',
    num: 16,
    question: '大语言模型Decoder-only架构中，每个词可以"偷看"后面的词进行预测。',
    answer: '×'
  },
  {
    type: 'tf',
    num: 17,
    question: '温度参数越高，模型输出的随机性越强。',
    answer: '√'
  },
  {
    type: 'tf',
    num: 18,
    question: 'RAG技术可以让LLM获取训练数据之外的最新知识。',
    answer: '√'
  },
  {
    type: 'tf',
    num: 19,
    question: '扩散模型在图像生成方面比GANs更不稳定。',
    answer: '×'
  },
  {
    type: 'tf',
    num: 20,
    question: '当前学术界已经完全否定了"随机鹦鹉"观点。',
    answer: '×'
  }
];

// Create quiz slides (2 questions per slide, last slide with 2)
let qIndex = 0;
while (qIndex < quizQuestions.length) {
  slide = pres.addSlide();
  slide.background = { color: 'FFFFFF' };

  slide.addText("测试题", {
    x: 0.5, y: 0.4, w: 9, h: 0.5,
    fontSize: 32, bold: true, color: COLORS.primary, fontFace: 'Arial'
  });

  const questionsOnSlide = Math.min(2, quizQuestions.length - qIndex);

  for (let i = 0; i < questionsOnSlide; i++) {
    const q = quizQuestions[qIndex];
    const startY = 1.3 + i * 2.2;

    // Question number and text
    addCard(slide, 0.5, startY, 9, 2, COLORS.lightText);
    slide.addText(`第${q.num}题  [${q.type === 'tf' ? '判断' : '单选'}]`, {
      x: 0.7, y: startY + 0.15, w: 8.6, h: 0.3,
      fontSize: 14, color: COLORS.lightText, fontFace: 'Arial'
    });
    slide.addText(q.question, {
      x: 0.7, y: startY + 0.5, w: 8.6, h: 1.2,
      fontSize: 16, color: COLORS.text, fontFace: 'Arial'
    });

    // Options for single choice
    if (q.type === 'single') {
      q.options.forEach((opt, optIdx) => {
        const optY = startY + 0.5 + (optIdx + 1) * 0.3;
        if (optY < startY + 1.8) {
          slide.addText(`${opt.key}. ${opt.text}`, {
            x: 0.9, y: optY, w: 8.4, h: 0.25,
            fontSize: 14, color: COLORS.text, fontFace: 'Arial'
          });
        }
      });
    }

    qIndex++;
  }
}

// Answer Key Slide
slide = pres.addSlide();
slide.background = { color: 'FFFFFF' };

slide.addText("参考答案", {
  x: 0.5, y: 0.4, w: 9, h: 0.5,
  fontSize: 32, bold: true, color: COLORS.primary, fontFace: 'Arial'
});

// Single choice answers
addCard(slide, 0.5, 1.1, 9, 1, COLORS.success);
slide.addText("单选题答案：", {
  x: 0.7, y: 1.3, w: 2, h: 0.3,
  fontSize: 18, bold: true, color: COLORS.success, fontFace: 'Arial'
});
slide.addText("B B B B C B B B B B C B B B B", {
  x: 2.7, y: 1.3, w: 6.6, h: 0.7,
  fontSize: 20, color: COLORS.success, fontFace: 'Arial'
});

// True/False answers
addCard(slide, 0.5, 2.3, 9, 1, COLORS.secondary);
slide.addText("判断题答案：", {
  x: 0.7, y: 2.5, w: 2, h: 0.3,
  fontSize: 18, bold: true, color: COLORS.secondary, fontFace: 'Arial'
});
slide.addText("× √ √ × ×", {
  x: 2.7, y: 2.5, w: 6.6, h: 0.7,
  fontSize: 20, color: COLORS.secondary, fontFace: 'Arial'
});

// Explanations
addCard(slide, 0.5, 3.5, 9, 1.8, COLORS.lightText);
slide.addText("简短解析：", {
  x: 0.7, y: 3.7, w: 8.6, h: 0.3,
  fontSize: 16, bold: true, color: COLORS.text, fontFace: 'Arial'
});
slide.addText([
  { text: "第16题：Decoder-only架构使用因果掩码，只能看前面的词", options: { breakLine: true, fontSize: 13 } },
  { text: "第17题：高温增加随机性，低温输出更确定", options: { breakLine: true, fontSize: 13 } },
  { text: "第18题：RAG通过检索外部知识库获取最新信息", options: { breakLine: true, fontSize: 13 } },
  { text: "第19题：扩散模型相比GANs更稳定、可控", options: { breakLine: true, fontSize: 13 } },
  { text: "第20题：争论仍在继续，'理解'的本质未定论", options: { breakLine: true, fontSize: 13 } }
], { x: 0.7, y: 4.1, w: 8.6, margin: 0 });

// ============================================
// Closing Slide
// ============================================
slide = pres.addSlide();
slide.background = { color: 'EFF6FF' };

slide.addText("谢谢！", {
  x: 2, y: 2, w: 6, h: 1,
  fontSize: 56, bold: true, color: COLORS.primary, fontFace: 'Arial', align: 'center'
});

slide.addText("Q & A", {
  x: 2, y: 3.2, w: 6, h: 0.6,
  fontSize: 36, color: COLORS.lightText, fontFace: 'Arial', align: 'center'
});

addRect(slide, 3.5, 4.2, 3, 0.08, COLORS.secondary);

// ============================================
// Save presentation
// ============================================

pres.writeFile({ fileName: "d:/workspace/document/AI技术培训.pptx" }).then(() => {
  console.log("PPT生成成功！");
}).catch(err => {
  console.error("生成失败：", err);
});
