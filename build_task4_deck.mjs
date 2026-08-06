import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

import { Presentation, PresentationFile } from "@oai/artifact-tool";


const baseDir = path.dirname(fileURLToPath(import.meta.url));
const outputDir = path.join(baseDir, "output");
const renderDir = path.join(baseDir, "rendered_slides");
const dataPath = path.join(outputDir, "presentation_data.json");
const finalPptx = path.join(outputDir, "task4_final_presentation.pptx");

const W = 1280;
const H = 720;
const C = {
  ink: "#000000",
  muted: "#555555",
  panel: "#EDEDED",
  rule: "#B8BCC4",
  accent: "#FF6B35",
  canvas: "#FFFFFF",
  softAccent: "#FFE3D6",
};


function money(value) {
  return new Intl.NumberFormat("en-IN", {
    style: "currency",
    currency: "INR",
    maximumFractionDigits: 0,
  }).format(value);
}


function pct(value, digits = 1) {
  return `${(value * 100).toFixed(digits)}%`;
}


function addText(slide, text, position, style = {}) {
  const shape = slide.shapes.add({
    geometry: "textbox",
    position,
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 },
  });
  shape.text = text;
  shape.text.style = {
    fontSize: style.fontSize ?? 20,
    bold: style.bold ?? false,
    color: style.color ?? C.ink,
    fontFace: "Helvetica Neue",
    fit: "shrink",
  };
  return shape;
}


function addPanel(slide, position, fill = C.panel, line = C.rule) {
  return slide.shapes.add({
    geometry: "rect",
    position,
    fill,
    line: { style: "solid", fill: line, width: 1 },
  });
}


function addRule(slide, x, y, width) {
  slide.shapes.add({
    geometry: "rect",
    position: { left: x, top: y, width, height: 2 },
    fill: C.ink,
    line: { style: "solid", fill: "none", width: 0 },
  });
}


function addSlideTitle(slide, title, eyebrow = "TASK 4") {
  addText(slide, eyebrow, { left: 54, top: 36, width: 220, height: 26 }, { fontSize: 15, bold: true, color: C.muted });
  addText(slide, title, { left: 54, top: 72, width: 880, height: 92 }, { fontSize: 39, bold: true });
  addRule(slide, 54, 170, 210);
}


function addMetric(slide, label, value, note, left, top, width = 220) {
  addPanel(slide, { left, top, width, height: 128 }, "#F7F7F7");
  addText(slide, label, { left: left + 18, top: top + 16, width: width - 36, height: 26 }, { fontSize: 16, bold: true, color: C.muted });
  addText(slide, value, { left: left + 18, top: top + 45, width: width - 36, height: 44 }, { fontSize: 30, bold: true, color: C.ink });
  addText(slide, note, { left: left + 18, top: top + 92, width: width - 36, height: 28 }, { fontSize: 14, color: C.muted });
}


function addBullets(slide, items, left, top, width, fontSize = 20, gap = 48) {
  items.forEach((item, index) => {
    const y = top + index * gap;
    slide.shapes.add({
      geometry: "rect",
      position: { left, top: y + 8, width: 9, height: 9 },
      fill: index === 0 ? C.accent : C.ink,
      line: { style: "solid", fill: "none", width: 0 },
    });
    addText(slide, item, { left: left + 24, top: y, width, height: gap - 4 }, { fontSize, color: C.ink });
  });
}


function addFooter(slide, index) {
  addText(slide, `Data Analytics Internship | Task 4 | ${index}`, { left: 54, top: 672, width: 340, height: 24 }, { fontSize: 13, color: C.muted });
}


async function writeBlob(filePath, blob) {
  await fs.writeFile(filePath, new Uint8Array(await blob.arrayBuffer()));
}


async function main() {
  const data = JSON.parse(await fs.readFile(dataPath, "utf8"));
  const totals = data.totals;
  const test = data.test;
  const segments = [...data.segments].sort((a, b) => b.realized_sales - a.realized_sales);
  const monthly = data.monthly;
  const categories = [...data.category].sort((a, b) => b.realized_sales - a.realized_sales);

  const presentation = Presentation.create({
    slideSize: { width: W, height: H },
  });

  // 1. Title
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addText(slide, "DATA STORYTELLING AND STATISTICAL VALIDATION", { left: 54, top: 44, width: 620, height: 34 }, { fontSize: 16, bold: true, color: C.muted });
    addText(slide, "Revenue recovery needs focus on order quality, not just channel growth", { left: 54, top: 150, width: 850, height: 235 }, { fontSize: 56, bold: true });
    addText(slide, "A stakeholder presentation built from Tasks 1-3: cleaned data, EDA, customer segmentation, and statistical validation.", { left: 58, top: 430, width: 660, height: 84 }, { fontSize: 23, color: C.muted });
    addPanel(slide, { left: 930, top: 130, width: 240, height: 360 }, C.panel);
    addText(slide, "Task 4", { left: 966, top: 176, width: 170, height: 54 }, { fontSize: 40, bold: true });
    addText(slide, "Hypothesis test summary and final presentation deck", { left: 966, top: 250, width: 164, height: 128 }, { fontSize: 22, color: C.muted });
    addFooter(slide, 1);
  }

  // 2. Narrative arc
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addSlideTitle(slide, "The analysis moved from data hygiene to a focused revenue recovery story");
    const steps = [
      ["Task 1", "Cleaned the dataset and prepared reliable fields."],
      ["Task 2", "Measured sales patterns through EDA and SQL questions."],
      ["Task 3", "Segmented customers and built an interactive dashboard."],
      ["Task 4", "Validated the story with a formal hypothesis test."],
    ];
    steps.forEach((step, i) => {
      const left = 90 + i * 292;
      addPanel(slide, { left, top: 270, width: 230, height: 210 }, i === 3 ? C.softAccent : "#F7F7F7", i === 3 ? C.accent : C.rule);
      addText(slide, step[0], { left: left + 22, top: 292, width: 160, height: 40 }, { fontSize: 26, bold: true });
      addText(slide, step[1], { left: left + 22, top: 352, width: 176, height: 96 }, { fontSize: 18, color: C.muted });
      if (i < steps.length - 1) addText(slide, ">", { left: left + 246, top: 348, width: 28, height: 40 }, { fontSize: 30, bold: true, color: C.accent });
    });
    addFooter(slide, 2);
  }

  // 3. Current state
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addSlideTitle(slide, "The issue is not demand volume. It is the gap between booked and realized revenue");
    addMetric(slide, "Orders analyzed", String(totals.orders), "Jan-Jun 2025", 70, 230);
    addMetric(slide, "Booked net sales", money(totals.bookedSales), "All order statuses", 326, 230, 248);
    addMetric(slide, "Realized sales", money(totals.realizedSales), "Delivered orders only", 610, 230, 248);
    addMetric(slide, "Return/cancel rate", pct(totals.failureRate), `${totals.failedOrders} failed orders`, 894, 230, 248);
    addText(slide, "More than half of orders did not become completed revenue. The business story is therefore about protecting realized sales and reducing leakage.", { left: 90, top: 430, width: 1040, height: 96 }, { fontSize: 25, bold: true });
    addFooter(slide, 3);
  }

  // 4. Segment deep-dive
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addSlideTitle(slide, "Customer segments show where value and risk overlap");
    slide.charts.add("bar", {
      position: { left: 70, top: 220, width: 640, height: 360 },
      categories: segments.map((row) => row.segment),
      series: [{ name: "Realized sales", values: segments.map((row) => Number(row.realized_sales)), fill: C.ink }],
      hasLegend: false,
      dataLabels: { showValue: true, position: "outEnd" },
      yAxis: { majorGridlines: { style: "solid", fill: "#DDDDDD", width: 1 } },
    });
    addPanel(slide, { left: 780, top: 230, width: 380, height: 300 }, "#F7F7F7");
    addText(slide, "The At-Risk / Recovery segment is both valuable and fragile.", { left: 808, top: 262, width: 320, height: 90 }, { fontSize: 27, bold: true });
    addText(slide, `It contributes ${money(data.riskSegment.realized_sales)} in realized sales while carrying a ${pct(data.riskSegment.avg_return_cancel_rate)} return/cancel rate.`, { left: 808, top: 376, width: 315, height: 90 }, { fontSize: 21, color: C.muted });
    addFooter(slide, 4);
  }

  // 5. Hypothesis setup
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addSlideTitle(slide, "We tested whether channel explains order success");
    addPanel(slide, { left: 84, top: 230, width: 500, height: 292 }, "#F7F7F7");
    addText(slide, "Hypotheses", { left: 112, top: 260, width: 250, height: 34 }, { fontSize: 26, bold: true });
    addBullets(
      slide,
      [
        "H0: Online and offline delivery rates are equal.",
        "H1: Online and offline delivery rates are different.",
        "Test: two-proportion z-test at alpha = 0.05.",
      ],
      112,
      320,
      405,
      19,
      54,
    );
    addPanel(slide, { left: 675, top: 230, width: 430, height: 292 }, C.softAccent, C.accent);
    addText(slide, "Why this matters", { left: 710, top: 260, width: 270, height: 36 }, { fontSize: 26, bold: true });
    addText(slide, "If one channel is statistically stronger, strategy can shift toward that channel. If not, the business should focus on operational and customer segment actions.", { left: 710, top: 322, width: 340, height: 142 }, { fontSize: 22, color: C.muted });
    addFooter(slide, 5);
  }

  // 6. Test result
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addSlideTitle(slide, "The observed channel difference is not statistically significant");
    addMetric(slide, "Online delivery rate", pct(test.rate_a), `${test.onlineSuccess}/${test.onlineTotal} orders`, 88, 230, 250);
    addMetric(slide, "Offline delivery rate", pct(test.rate_b), `${test.offlineSuccess}/${test.offlineTotal} orders`, 376, 230, 250);
    addMetric(slide, "p-value", test.p_value.toFixed(3), "Above alpha = 0.05", 664, 230, 220);
    addMetric(slide, "95% CI", `${pct(test.ci_low)} to ${pct(test.ci_high)}`, "Interval crosses zero", 922, 230, 260);
    addText(slide, "Decision: fail to reject the null hypothesis. Channel should be monitored, but it is not validated as the main driver of delivery success.", { left: 98, top: 440, width: 1020, height: 96 }, { fontSize: 27, bold: true });
    addFooter(slide, 6);
  }

  // 7. Recommendation
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addSlideTitle(slide, "Management action should target order-quality recovery");
    addBullets(
      slide,
      [
        "Protect Champion Customers with loyalty offers and priority service.",
        "Launch recovery actions for At-Risk customers with high failed-order behavior.",
        "Track realized sales, delivery rate, repeat rate, and return/cancel rate in every review.",
        "Investigate returns and cancellations before shifting channel strategy.",
      ],
      118,
      240,
      900,
      25,
      74,
    );
    addFooter(slide, 7);
  }

  // 8. Close
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.canvas;
    addText(slide, "The validated conclusion", { left: 60, top: 54, width: 420, height: 34 }, { fontSize: 18, bold: true, color: C.muted });
    addText(slide, "Grow revenue by reducing leakage, not by assuming channel is the cause", { left: 60, top: 150, width: 870, height: 190 }, { fontSize: 52, bold: true });
    addText(slide, "Task 4 resolves the earlier analysis: customer segment recovery and order-quality improvement are the clearest next actions, while the channel difference remains statistically unproven.", { left: 66, top: 402, width: 740, height: 110 }, { fontSize: 25, color: C.muted });
    addPanel(slide, { left: 930, top: 155, width: 240, height: 300 }, C.panel);
    addText(slide, "Next review", { left: 966, top: 196, width: 170, height: 38 }, { fontSize: 27, bold: true });
    addText(slide, "Monitor KPI movement after recovery actions: realized sales, delivery rate, return/cancel rate, repeat rate.", { left: 966, top: 256, width: 164, height: 146 }, { fontSize: 20, color: C.muted });
    addFooter(slide, 8);
  }

  await fs.mkdir(outputDir, { recursive: true });
  await fs.mkdir(renderDir, { recursive: true });

  for (const [index, slide] of presentation.slides.items.entries()) {
    const png = await presentation.export({ slide, format: "png", scale: 1 });
    await writeBlob(path.join(renderDir, `slide-${String(index + 1).padStart(2, "0")}.png`), png);
    const layout = await slide.export({ format: "layout" });
    await fs.writeFile(path.join(renderDir, `slide-${String(index + 1).padStart(2, "0")}.layout.json`), await layout.text());
  }

  const montage = await presentation.export({ format: "webp", montage: true, scale: 1 });
  await writeBlob(path.join(renderDir, "task4_deck_montage.webp"), montage);

  const pptx = await PresentationFile.exportPptx(presentation);
  await pptx.save(finalPptx);
  console.log(`Deck exported: ${finalPptx}`);
}


main().catch((error) => {
  console.error(error);
  process.exit(1);
});
