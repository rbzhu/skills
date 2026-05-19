const pptxgen = require("pptxgenjs");

let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'AI Training';
pres.title = 'Backpropagation Explained';

const COLORS = {
  primary: '1E40AF',
  secondary: '3B82F6',
  accent: 'F59E0B',
  bg: 'FFFFFF',
  text: '1F2937'
};

// Cover
let slide = pres.addSlide();
slide.background = { color: '1E40AF' };
slide.addText("Backpropagation Explained", {x: 1, y: 2.0, w: 8, fontSize: 48, bold: true, color: 'FFFFFF', align: 'center'});
slide.addText("The Soul of Neural Networks", {x: 1, y: 2.8, w: 8, fontSize: 24, color: '#93C5FD', align: 'center'});
slide.addShape(pres.shapes.LINE, {x: 1, y: 4.0, w: 8, h: 0, line: {color: '#F59E0B', width: 6}});
slide.addText("Deep Learning Fundamentals", {x: 1, y: 4.3, w: 8, fontSize: 18, color: '#E0F2FE', align: 'center'});

// Summary - All slides combined into simple format
slide = pres.addSlide();
slide.background = { color: COLORS.bg };
slide.addText("Backpropagation Explained", {x: 0.5, y: 0.4, w: 9, fontSize: 28, bold: true, color: COLORS.primary});

slide.addText("What is Backpropagation?", {x: 0.5, y: 1.0, w: 9, fontSize: 18, color: COLORS.text});
slide.addText("Backpropagation is an algorithm that calculates gradients of the loss function with respect to each weight. The core formula is w_new = w_old - learning_rate * gradient.", {x: 0.5, y: 1.4, w: 9, fontSize: 14, color: COLORS.text});

slide.addText("Why Called Backward?", {x: 0.5, y: 2.0, w: 9, fontSize: 16, bold: true, color: COLORS.secondary});
slide.addText("Error propagates from output to input, opposite to data flow. Forward is Input to Output, Backward is Output to Input.", {x: 0.5, y: 2.4, w: 9, fontSize: 14, color: COLORS.text});

slide.addText("Forward Propagation Review", {x: 0.5, y: 3.1, w: 9, fontSize: 18, bold: true, color: COLORS.primary});
slide.addText("Forward is Input to Output. z = w*x + b (weighted sum). a = sigma(z) (activation).", {x: 0.5, y: 3.4, w: 9, fontSize: 14, color: COLORS.text});
slide.addText("Chain Rule: If y = f(g(x)), then dy/dx = (dy/df) * (df/dx).", {x: 0.5, y: 4.0, w: 9, fontSize: 15, color: COLORS.text, align: 'center', fontFace: 'Consolas'});

slide.addText("Computing Gradients", {x: 0.5, y: 4.7, w: 9, fontSize: 18, bold: true, color: COLORS.primary});
slide.addText("Gradient = dLoss/dw (partial derivative).", {x: 0.5, y: 5.0, w: 9, fontSize: 14, color: COLORS.text});
slide.addText("Weight Update: w_new = w_old - alpha * gradient (Gradient Descent). Learning rate controls step size.", {x: 0.5, y: 5.4, w: 9, fontSize: 14, color: COLORS.text});

slide.addText("Complete Example", {x: 0.5, y: 5.9, w: 9, fontSize: 18, bold: true, color: COLORS.primary});
slide.addText("1. Input x, init weights w -> 2. Forward: compute y_pred -> 3. Loss = L(y_pred, y_true) -> 4. Backprop: compute dL/dw -> 5. Update: w = w - alpha*grad -> 6. Repeat until converge", {x: 0.5, y: 6.2, w: 9, fontSize: 13, color: COLORS.text});

slide.addText("Gradient Descent vs Backprop", {x: 0.5, y: 6.8, w: 9, fontSize: 18, bold: true, color: COLORS.primary});
slide.addText("GD is update strategy (how to update). Backprop is computation method (how to calc gradient). Both work together for training.", {x: 0.5, y: 7.2, w: 9, fontSize: 14, color: COLORS.text});

slide.addText("Common Questions", {x: 0.5, y: 7.6, w: 9, fontSize: 18, bold: true, color: COLORS.primary});
slide.addText("Q1: Backprop only for fully connected layers? A1: No! Extends to CNN, RNN, attention, and other architectures.", {x: 0.5, y: 8.0, w: 9, fontSize: 12, color: COLORS.text});
slide.addText("Q2: Why not brute force optimal weights? A2: Too many parameters. Backprop is much more efficient with gradient guidance.", {x: 0.5, y: 8.4, w: 9, fontSize: 12, color: COLORS.text});
slide.addText("Summary", {x: 0.5, y: 8.8, w: 9, fontSize: 18, bold: true, color: COLORS.primary});
slide.addText("Core Concepts: Backprop is gradient computation, Gradient Descent is weight update, Chain Rule is composite function derivative.", {x: 0.5, y: 9.2, w: 9, fontSize: 14, color: COLORS.text});
slide.addText("Key Takeaways: Gradient tells direction, learning rate controls step, iterate until convergence.", {x: 0.5, y: 9.6, w: 9, fontSize: 14, color: COLORS.text});

// Closing
slide = pres.addSlide();
slide.background = { color: '1E40AF' };
slide.addText("Thank You", {x: 1, y: 2.0, w: 8, fontSize: 48, bold: true, color: 'FFFFFF', align: 'center'});
slide.addText("Q & A", {x: 3, y: 4.0, w: 4, fontSize: 24, color: '#FFFFFF', align: 'center'});

// Save
pres.writeFile({ fileName: "d:/workspace/document/Backpropagation_Simple.pptx" });
