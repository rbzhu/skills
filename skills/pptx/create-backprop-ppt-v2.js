const pptxgen = require("pptxgenjs");

let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'AI Training';
pres.title = 'Backpropagation Explained';

const COLORS = {
  text: '000000',
  primary: '1E40AF',
  secondary: '3B82F6',
  accent: 'F59E0B',
  success: '10B981',
  bg: 'FFFFFF',
  lightBg: 'F3F4F6'
};

function addRect(slide, x, y, w, h, color) {
  slide.addShape(pres.shapes.RECTANGLE, {x, y, w, h, fill: {color}, line: {type: 'none'}});
}

function addCard(slide, x, y, w, h, accentColor) {
  addRect(slide, x, y, w, h, COLORS.lightBg);
  addRect(slide, x, y, 0.08, h, accentColor);
}

function addBullets(slide, items, x, y, w, fontSize, bulletColor) {
  slide.addText(items.map(function(item) {
    return {
      text: item,
      options: { bullet: true, breakLine: true, fontSize: fontSize, color: COLORS.text, bullet: { color: bulletColor || COLORS.primary } }
    };
  }), { x: x, y: y, w: w, margin: 0 });
}

function addTextBox(slide, text, options) {
  slide.addText(text, options);
}

// Cover
let slide = pres.addSlide();
slide.background = { color: '1E40AF' };
addTextBox(slide, "Backpropagation Explained", {x: 1, y: 2.0, w: 8, fontSize: 48, bold: true, color: 'FFFFFF', align: 'center'});
addTextBox(slide, "The Soul of Neural Networks", {x: 1, y: 2.8, w: 8, fontSize: 24, color: '#93C5FD', align: 'center'});
addRect(slide, 1, 4.0, 8, 0.08, COLORS.accent);
addTextBox(slide, "Deep Learning Fundamentals", {x: 1, y: 4.3, w: 8, fontSize: 18, color: '#E0F2FE', align: 'center'});

// TOC
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "Table of Contents", {x: 0.5, y: 0.4, w: 9, fontSize: 36, bold: true, color: COLORS.primary});

const toc = [
  "01 What is Backpropagation", "02 Forward Propagation Review", "03 Why Need Backprop",
  "04 Core Idea", "05 Chain Rule", "06 Computing Gradients",
  "07 Weight Update", "08 Complete Example", "09 Gradient Descent",
  "10 Backprop vs Forward", "11 Common Questions", "12 Summary"
];

toc.forEach((item, i) => {
  addCard(slide, 0.5, 1.2 + i * 0.35, 9, 0.32, COLORS.primary);
  addTextBox(slide, item, {x: 0.7, y: 1.2 + i * 0.35 + 0.03, w: 8.6, fontSize: 14, color: COLORS.text});
});

// What is Backpropagation
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "01 What is Backpropagation", {x: 0.5, y: 0.4, w: 9, fontSize: 26, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 1.0, COLORS.primary);
addTextBox(slide, "Definition", {x: 0.7, y: 1.3, w: 8.6, fontSize: 18, bold: true, color: COLORS.primary});
addTextBox(slide, "Backpropagation is an algorithm for training neural networks that calculates the gradient of the loss function with respect to each weight, allowing weights to be adjusted to minimize the loss.", {x: 0.7, y: 1.6, w: 8.6, fontSize: 13, color: COLORS.text});

addCard(slide, 0.5, 2.4, 9, 0.6, COLORS.accent);
addTextBox(slide, "Core Formula", {x: 0.7, y: 2.5, w: 8.6, fontSize: 16, bold: true, color: COLORS.accent});
addTextBox(slide, "w_new = w_old - learning_rate * gradient", {x: 0.7, y: 2.8, w: 8.6, fontSize: 20, color: COLORS.text, align: 'center', fontFace: 'Consolas'});

addCard(slide, 0.5, 3.2, 9, 1.2, COLORS.secondary);
addTextBox(slide, "Why Called Backward?", {x: 0.7, y: 3.3, w: 8.6, fontSize: 16, bold: true, color: COLORS.secondary});
addBullets(slide, ["Error propagates from output to input", "Opposite direction of data flow", "Forward: Input to Output", "Backward: Output to Input"], 0.7, 3.6, 8.6, 13, COLORS.secondary);

// Forward Propagation Review
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "02 Forward Propagation Review", {x: 0.5, y: 0.4, w: 9, fontSize: 26, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.5, COLORS.secondary);
addTextBox(slide, "Forward: Input to Output", {x: 0.7, y: 1.3, w: 8.6, fontSize: 16, bold: true, color: COLORS.secondary});

addCard(slide, 0.5, 1.8, 4.3, 1.6, COLORS.primary);
addTextBox(slide, "Single Layer Computation", {x: 0.7, y: 1.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.primary});
addBullets(slide, ["z = w*x + b (weighted sum)", "a = sigma(z) (activation)", "sigma can be ReLU, Sigmoid, etc."], 0.7, 2.2, 3.9, 12, COLORS.primary);

addCard(slide, 5.2, 1.8, 4.3, 1.6, COLORS.success);
addTextBox(slide, "Overall Flow", {x: 5.4, y: 1.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.success});
addBullets(slide, ["Input to Hidden to Output", "Each layer does linear + activation", "Get final prediction", "Compute error with true label"], 5.4, 2.2, 3.9, 12, COLORS.success);

addCard(slide, 0.5, 3.6, 9, 0.6, COLORS.accent);
addTextBox(slide, "Question: With forward prop, why need backward?", {x: 0.7, y: 3.7, w: 8.6, fontSize: 14, color: COLORS.accent});

// Why Need Backprop
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "03 Why Need Backpropagation", {x: 0.5, y: 0.4, w: 9, fontSize: 26, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 1.5, COLORS.accent);
addTextBox(slide, "Core Challenge: How to Adjust Weights?", {x: 0.7, y: 1.3, w: 8.6, fontSize: 15, bold: true, color: COLORS.accent});
addBullets(slide, ["Loss tells us how wrong we are", "But not WHICH weight causes error", "Should weight increase or decrease?", "Need method to compute each weight's impact"], 0.7, 1.6, 8.6, 12, COLORS.accent);

addCard(slide, 0.5, 2.9, 9, 1.4, COLORS.secondary);
addTextBox(slide, "Intuitive: Error Attribution", {x: 0.7, y: 3.0, w: 8.6, fontSize: 14, bold: true, color: COLORS.secondary});
addBullets(slide, ["Final error depends on w1, w2, ..., wn", "Need dLoss/dwi (gradient)", "Gradient tells change direction", "Negative gradient = decrease error direction"], 0.7, 3.3, 8.6, 12, COLORS.secondary);

// Core Idea
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "04 Core Idea", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.5, COLORS.success);
addTextBox(slide, "Divide and Conquer + Chain Computation", {x: 0.7, y: 1.3, w: 8.6, fontSize: 16, bold: true, color: COLORS.success});

addCard(slide, 0.5, 1.8, 4.3, 1.8, COLORS.primary);
addTextBox(slide, "Core Steps", {x: 0.7, y: 1.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.primary});
slide.addText([
  {text: "1. Forward: Compute prediction and loss", options: {bullet: true, breakLine: true, fontSize: 12, color: COLORS.text}},
  {text: "2. Compute output layer gradient", options: {bullet: true, breakLine: true, fontSize: 12, color: COLORS.text}},
  {text: "3. Propagate error layer by layer", options: {bullet: true, breakLine: true, fontSize: 12, color: COLORS.text}},
  {text: "4. Update all weights", options: {bullet: true, breakLine: true, fontSize: 12, color: COLORS.text}}
], {x: 0.7, y: 2.2, w: 3.9, margin: 0});

addCard(slide, 5.2, 1.8, 4.3, 1.8, COLORS.secondary);
addTextBox(slide, "Key Advantages", {x: 5.4, y: 1.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.secondary});
addBullets(slide, ["Reuse intermediate results", "Efficient O(n) computation", "Works for any network depth", "Foundation of modern deep learning"], 5.4, 2.2, 3.9, 12, COLORS.secondary);

// Chain Rule
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "05 Chain Rule", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.8, COLORS.accent);
addTextBox(slide, "Math: Derivative of Composite Functions", {x: 0.7, y: 1.3, w: 8.6, fontSize: 16, bold: true, color: COLORS.accent});
addTextBox(slide, "If y = f(g(x)), then dy/dx = (dy/df) * (df/dx)", {x: 0.7, y: 1.5, w: 8.6, fontSize: 15, color: COLORS.text, align: 'center', fontFace: 'Consolas'});

addCard(slide, 0.5, 2.2, 9, 1.4, COLORS.primary);
addTextBox(slide, "In Neural Networks", {x: 0.7, y: 2.3, w: 8.6, fontSize: 14, bold: true, color: COLORS.primary});
addBullets(slide, ["Loss = L(output)", "output = f(hidden)", "hidden = g(input)", "dL/dinput = (dL/dout) * (dout/dhid) * (dhid/din)"], 0.7, 2.6, 8.6, 11, COLORS.primary});

addCard(slide, 0.5, 3.8, 9, 0.6, COLORS.secondary);
addTextBox(slide, "Intuitive: Error Attribution Contribution", {x: 0.7, y: 3.9, w: 8.6, fontSize: 13, color: COLORS.secondary});

// Computing Gradient
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "06 Computing Gradients", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.5, COLORS.accent);
addTextBox(slide, "Gradient = dLoss/dw (partial derivative)", {x: 0.7, y: 1.3, w: 8.6, fontSize: 15, color: COLORS.accent, align: 'center'});

addCard(slide, 0.5, 1.8, 4.3, 1.6, COLORS.primary);
addTextBox(slide, "Output Layer Gradient", {x: 0.7, y: 1.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.primary});
addBullets(slide, ["dL/dz_out = dL/da * sigma'(z)", "sigma' is activation derivative", "Direct computation, no chain"], 0.7, 2.2, 3.9, 12, COLORS.primary});

addCard(slide, 5.2, 1.8, 4.3, 1.6, COLORS.secondary);
addTextBox(slide, "Hidden Layer Gradient", {x: 5.4, y: 1.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.secondary});
addBullets(slide, ["Error passed from next layer", "dL/dz_hid = (error * w) * sigma'(z)", "Compute layer by layer", "Weighted sum of errors"], 5.4, 2.2, 3.9, 12, COLORS.secondary});

addCard(slide, 0.5, 3.6, 9, 0.8, COLORS.success);
addTextBox(slide, "Gradient tells us how much each weight contributes to final error and which direction to adjust", {x: 0.7, y: 3.7, w: 8.6, fontSize: 12, color: COLORS.success});

// Weight Update
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "07 Weight Update", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.6, COLORS.accent);
addTextBox(slide, "Update Formula: Gradient Descent", {x: 0.7, y: 1.3, w: 8.6, fontSize: 16, bold: true, color: COLORS.accent});
addTextBox(slide, "w_new = w_old - alpha * gradient", {x: 0.7, y: 1.5, w: 8.6, fontSize: 20, color: COLORS.text, align: 'center', fontFace: 'Consolas'});

addCard(slide, 0.5, 1.9, 4.3, 1.4, COLORS.primary);
addTextBox(slide, "Learning Rate Alpha", {x: 0.7, y: 2.0, w: 3.9, fontSize: 14, bold: true, color: COLORS.primary});
addBullets(slide, ["Controls update step size", "Too small: slow convergence", "Too large: oscillate or diverge", "Common: 0.001, 0.01, 0.1"], 0.7, 2.3, 3.9, 12, COLORS.primary});

addCard(slide, 5.2, 1.9, 4.3, 1.4, COLORS.secondary);
addTextBox(slide, "Understanding Direction", {x: 5.4, y: 2.0, w: 3.9, fontSize: 14, bold: true, color: COLORS.secondary});
addBullets(slide, ["Gradient points to fastest growth", "Negative gradient = fastest decrease", "Update in negative direction", "Like walking downhill steepest path"], 5.4, 2.3, 3.9, 12, COLORS.secondary});

addCard(slide, 0.5, 3.5, 9, 0.6, COLORS.success);
addTextBox(slide, "Intuitive: Hiking Down to Find Valley", {x: 0.7, y: 3.6, w: 8.6, fontSize: 14, color: COLORS.success, align: 'center'});

// Complete Example
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "08 Complete Example", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

const steps = [
  {num: '1', text: 'Input x, init weights w', color: COLORS.primary},
  {num: '2', text: 'Forward: compute y_pred', color: COLORS.primary},
  {num: '3', text: 'Loss = L(y_pred, y_true)', color: COLORS.primary},
  {num: '4', text: 'Backprop: compute dL/dw', color: COLORS.secondary},
  {num: '5', text: 'Update: w = w - alpha*grad', color: COLORS.accent},
  {num: '6', text: 'Repeat until converge', color: COLORS.success}
];

steps.forEach((step, i) => {
  const x = 0.5 + (i % 3) * 3.2;
  const y = 1.2 + Math.floor(i / 3) * 1.7;
  addCard(slide, x, y, 3.0, 1.4, step.color);
  addTextBox(slide, step.num, {x: x + 1.1, y: y + 0.15, w: 0.6, fontSize: 32, bold: true, color: step.color});
  addTextBox(slide, step.text, {x: x + 0.1, y: y + 0.65, w: 2.7, fontSize: 11, color: COLORS.text, align: 'center'});
});

addCard(slide, 0.5, 4.5, 9, 0.5, COLORS.accent);
addTextBox(slide, "Key: Each iteration has one forward + one backward pass", {x: 0.7, y: 4.6, w: 8.6, fontSize: 13, color: COLORS.accent, align: 'center'});

// Gradient Descent
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "09 Gradient Descent", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 4.3, 1.6, COLORS.primary);
addTextBox(slide, "What is Gradient Descent?", {x: 0.7, y: 1.3, w: 3.9, fontSize: 14, bold: true, color: COLORS.primary});
addBullets(slide, ["An optimization algorithm", "Goal: find optimal weights minimizing loss", "Method: iterate along negative gradient", "Widely used in ML"], 0.7, 1.6, 3.9, 12, COLORS.primary});

addCard(slide, 5.2, 1.2, 4.3, 1.6, COLORS.secondary);
addTextBox(slide, "GD vs Backprop", {x: 5.4, y: 1.3, w: 3.9, fontSize: 14, bold: true, color: COLORS.secondary});
addBullets(slide, ["GD: update strategy (how to update)", "Backprop: computation method (how to calc)", "Both work together for training", "Backprop provides gradient to GD"], 5.4, 1.6, 3.9, 12, COLORS.secondary});

addCard(slide, 0.5, 3.0, 9, 0.5, COLORS.accent);
addTextBox(slide, "Relationship: Backprop computes gradient, Gradient Descent uses gradient to update weights", {x: 0.7, y: 3.1, w: 8.6, fontSize: 13, color: COLORS.accent});

addCard(slide, 0.5, 3.7, 9, 0.7, COLORS.success);
addTextBox(slide, "Analogy: GD is the driver, Backprop is the navigation system", {x: 0.7, y: 3.8, w: 8.6, fontSize: 13, color: COLORS.success, align: 'center'});

// Backprop vs Forward
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "10 Backprop vs Forward Propagation", {x: 0.5, y: 0.4, w: 9, fontSize: 26, bold: true, color: COLORS.primary});

slide.addTable([
  [{text: 'Dimension', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: 'Forward', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}, {text: 'Backward', options: {fill: {color: COLORS.primary}, color: 'FFFFFF', bold: true}}],
  ['Direction', 'Input to Output', 'Output to Input'],
  ['Purpose', 'Compute prediction', 'Compute gradient'],
  ['Content', 'z=wx+b, a=sigma(z)', 'dLoss/dw'],
  ['Dependency', 'Weights & activation', 'Forward results'],
  ['Complexity', 'O(n)', 'O(n)'],
  ['Analogy', 'Start to finish', 'Finish to start']
], {x: 0.5, y: 1.0, w: 9, border: {pt: 1, color: 'E5E7EB'}, colW: [2.5, 3.25, 3.25]});

addCard(slide, 0.5, 3.8, 9, 0.6, COLORS.secondary);
addTextBox(slide, "Both essential: Forward provides data foundation, Backward provides improvement direction", {x: 0.7, y: 3.9, w: 8.6, fontSize: 12, color: COLORS.secondary, align: 'center'});

// Common Questions
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "11 Common Questions", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 9, 0.5, COLORS.accent);
addTextBox(slide, "Q1: Backprop only for fully connected layers?", {x: 0.7, y: 1.3, w: 8.6, fontSize: 14, bold: true, color: COLORS.accent});
addTextBox(slide, "A1: No! Extends to CNN, RNN, attention, and other architectures", {x: 0.7, y: 1.5, w: 8.6, fontSize: 12, color: COLORS.text});

addCard(slide, 0.5, 1.8, 9, 0.5, COLORS.accent);
addTextBox(slide, "Q2: Why not brute force optimal weights?", {x: 0.7, y: 1.9, w: 8.6, fontSize: 14, bold: true, color: COLORS.accent});
addTextBox(slide, "A2: Too many parameters. Backprop is much more efficient with gradient guidance", {x: 0.7, y: 2.1, w: 8.6, fontSize: 12, color: COLORS.text});

addCard(slide, 0.5, 2.4, 9, 0.5, COLORS.accent);
addTextBox(slide, "Q3: Deeper network means harder backprop?", {x: 0.7, y: 2.5, w: 8.6, fontSize: 14, bold: true, color: COLORS.accent});
addTextBox(slide, "A3: More computation, same principle. Main issues: vanishing/exploding gradients", {x: 0.7, y: 2.7, w: 8.6, fontSize: 12, color: COLORS.text});

addCard(slide, 0.5, 3.0, 9, 0.5, COLORS.accent);
addTextBox(slide, "Q4: Is learning rate fixed?", {x: 0.7, y: 3.1, w: 8.6, fontSize: 14, bold: true, color: COLORS.accent});
addTextBox(slide, "A4: Can adjust (learning rate decay) or use advanced optimizers (Adam, RMSprop)", {x: 0.7, y: 3.3, w: 8.6, fontSize: 12, color: COLORS.text});

addCard(slide, 0.5, 3.6, 9, 0.5, COLORS.accent);
addTextBox(slide, "Q5: Backprop guarantees optimal solution?", {x: 0.7, y: 3.7, w: 8.6, fontSize: 14, bold: true, color: COLORS.accent});
addTextBox(slide, "A5: Not always, may find local optimum. Works well in practice with random init", {x: 0.7, y: 3.9, w: 8.6, fontSize: 12, color: COLORS.text});

// Summary
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
addTextBox(slide, "12 Summary", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

addCard(slide, 0.5, 1.2, 4.3, 1.4, COLORS.primary);
addTextBox(slide, "Core Concepts", {x: 0.7, y: 1.3, w: 3.9, fontSize: 14, bold: true, color: COLORS.primary});
addBullets(slide, ["Backprop: gradient computation algorithm", "Gradient Descent: weight update strategy", "Chain Rule: composite function derivative", "Divide and conquer: layer by layer"], 0.7, 1.6, 3.9, 11, COLORS.primary});

addCard(slide, 5.2, 1.2, 4.3, 1.4, COLORS.secondary);
addTextBox(slide, "Key Points", {x: 5.4, y: 1.3, w: 3.9, fontSize: 14, bold: true, color: COLORS.secondary});
addBullets(slide, ["Forward: compute prediction", "Backward: propagate error", "Gradient: guide direction", "Update: improve model"], 5.4, 1.6, 3.9, 11, COLORS.secondary});

addCard(slide, 0.5, 2.8, 4.3, 1.4, COLORS.success);
addTextBox(slide, "Math Intuition", {x: 0.7, y: 2.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.success});
addBullets(slide, ["Gradient is rate of change", "Negative gradient is downhill", "Learning rate is step size", "Convergence is reaching bottom"], 0.7, 3.2, 3.9, 11, COLORS.success});

addCard(slide, 5.2, 2.8, 4.3, 1.4, COLORS.accent);
addTextBox(slide, "Value", {x: 5.4, y: 2.9, w: 3.9, fontSize: 14, bold: true, color: COLORS.accent});
addBullets(slide, ["Core of deep learning", "Foundation of neural training", "Used by almost all models", "Essential to understand"], 5.4, 3.2, 3.9, 11, COLORS.accent});

addCard(slide, 0.5, 4.4, 9, 0.5, COLORS.primary);
addTextBox(slide, "Backpropagation is the reverse chain differentiation of neural networks - the algorithmic cornerstone of modern AI", {x: 0.7, y: 4.5, w: 8.6, fontSize: 13, color: COLORS.primary, align: 'center'});

// Closing
slide = pres.addSlide();
slide.background = { color: '1E40AF' };
addTextBox(slide, "Thank You", {x: 1, y: 2.0, w: 8, fontSize: 48, bold: true, color: 'FFFFFF', align: 'center'});
addRect(slide, 3, 3.5, 4, 0.08, COLORS.accent);
addTextBox(slide, "Backpropagation: Key to Deep Learning", {x: 1, y: 3.8, w: 8, fontSize: 20, color: '#93C5FD', align: 'center'});
addTextBox(slide, "Q & A", {x: 3, y: 4.5, w: 4, fontSize: 24, color: '#FFFFFF', align: 'center'});

// Save
pres.writeFile({ fileName: "d:/workspace/document/反向传播算法详解.pptx" });
