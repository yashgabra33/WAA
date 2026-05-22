/**
 * PPTX helper functions and theme constants for WAA PowerPoint generation.
 */
const C = {
  bg:       "080F1C",
  bgCard:   "0D1729",
  border:   "1E2D48",
  nav:      "0B3D91",
  teal:     "0E7A7A",
  amber:    "E8931A",
  crim:     "C0392B",
  slate:    "4A4A6A",
  steel:    "1F6FBF",
  textPri:  "F0F5FF",
  textSec:  "B8C4D8",
  textMut:  "7A8AAA",
  white:    "FFFFFF",
  gridLine: "1E2D48",
};

function makeShadow() {
  return { type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity: 0.25 };
}

function addCard(slide, x, y, w, h, accentColor) {
  slide.addShape("rect", {
    x,
    y,
    w,
    h,
    fill: { color: C.bgCard },
    line: { color: C.border, pt: 0.5 },
    shadow: makeShadow(),
  });
  slide.addShape("rect", {
    x,
    y,
    w: 0.04,
    h,
    fill: { color: accentColor },
    line: { color: accentColor, pt: 0 },
  });
}

function addSectionLabel(slide, text, y) {
  slide.addText(text.toUpperCase(), {
    x: 0.5,
    y,
    w: 12.3,
    h: 0.22,
    fontSize: 7,
    bold: true,
    charSpacing: 3,
    color: C.amber,
    fontFace: "Courier New",
    align: "left",
    valign: "middle",
    margin: 0,
  });
  slide.addShape("line", {
    x: 0.5,
    y: y + 0.22,
    w: 12.3,
    h: 0,
    line: { color: C.border, pt: 0.5 },
  });
}

function addHeader(slide, title, subtitle) {
  slide.background = { color: C.bg };
  slide.addShape("rect", {
    x: 0,
    y: 0,
    w: 13.3,
    h: 0.7,
    fill: { color: C.bgCard },
    line: { color: C.border, pt: 0.5 },
  });
  slide.addShape("rect", {
    x: 0,
    y: 0,
    w: 0.06,
    h: 0.7,
    fill: { color: C.amber },
    line: { color: C.amber, pt: 0 },
  });
  slide.addText("WAA", {
    x: 0.15,
    y: 0,
    w: 1,
    h: 0.7,
    fontSize: 20,
    bold: true,
    color: C.amber,
    fontFace: "Georgia",
    valign: "middle",
    margin: 0,
  });
  slide.addText(title, {
    x: 1.1,
    y: 0,
    w: 8,
    h: 0.7,
    fontSize: 14,
    bold: true,
    color: C.textPri,
    fontFace: "Georgia",
    valign: "middle",
    margin: 0,
  });
  if (subtitle) {
    slide.addText(subtitle, {
      x: 9.1,
      y: 0,
      w: 4,
      h: 0.7,
      fontSize: 8,
      color: C.textMut,
      fontFace: "Courier New",
      align: "right",
      valign: "middle",
      margin: 0,
    });
  }
}

function addKPI(slide, x, y, w, h, label, value, sub, accent) {
  addCard(slide, x, y, w, h, accent);
  slide.addText(label.toUpperCase(), {
    x: x + 0.1,
    y: y + 0.08,
    w: w - 0.15,
    h: 0.18,
    fontSize: 6.5,
    color: C.textMut,
    fontFace: "Courier New",
    charSpacing: 2,
    margin: 0,
  });
  slide.addText(String(value), {
    x: x + 0.1,
    y: y + 0.26,
    w: w - 0.15,
    h: 0.42,
    fontSize: 22,
    bold: true,
    color: C.textPri,
    fontFace: "Georgia",
    valign: "top",
    margin: 0,
  });
  if (sub) {
    slide.addText(sub, {
      x: x + 0.1,
      y: y + 0.68,
      w: w - 0.15,
      h: 0.18,
      fontSize: 7,
      color: C.textMut,
      fontFace: "Courier New",
      italic: true,
      margin: 0,
    });
  }
}

function addHBarChart(slide, data, opts) {
  const { x, y, w, h, title, barColor } = opts;
  const maxVal = Math.max(...data.map((d) => d.value), 1);
  const barAreaW = w - 2.2;
  const barH = Math.min((h - 0.5) / data.length - 0.04, 0.22);
  const startY = y + 0.4;

  if (title) {
    slide.addText(title, {
      x,
      y,
      w,
      h: 0.3,
      fontSize: 9,
      bold: true,
      color: C.textPri,
      fontFace: "Georgia",
      margin: 0,
    });
  }

  data.forEach((d, i) => {
    const rowY = startY + i * (barH + 0.04);
    const bw = Math.max((d.value / maxVal) * barAreaW, 0.05);
    const col = d.color || barColor || C.steel;
    slide.addText(String(d.label).substring(0, 22), {
      x,
      y: rowY,
      w: 2.1,
      h: barH,
      fontSize: 7.5,
      color: C.textSec,
      fontFace: "Courier New",
      align: "right",
      valign: "middle",
      margin: 0,
    });
    slide.addShape("rect", {
      x: x + 2.15,
      y: rowY,
      w: bw,
      h: barH,
      fill: { color: col },
      line: { color: col, pt: 0 },
    });
    slide.addText(String(d.value), {
      x: x + 2.15 + bw + 0.04,
      y: rowY,
      w: 0.4,
      h: barH,
      fontSize: 7,
      color: C.textPri,
      fontFace: "Courier New",
      valign: "middle",
      margin: 0,
    });
  });
}

function addVBarChart(slide, data, opts) {
  const { x, y, w, h, title, barColor } = opts;
  const maxVal = Math.max(...data.map((d) => d.value), 1);
  const barAreaH = h - 0.7;
  const startY = y + 0.35;
  const barW = Math.min((w - 0.3) / data.length - 0.06, 0.5);
  const startX = x + 0.15;

  if (title) {
    slide.addText(title, {
      x,
      y,
      w,
      h: 0.28,
      fontSize: 9,
      bold: true,
      color: C.textPri,
      fontFace: "Georgia",
      margin: 0,
    });
  }

  data.forEach((d, i) => {
    const bx = startX + i * (barW + 0.06);
    const bh = Math.max((d.value / maxVal) * barAreaH, 0.04);
    const by = startY + barAreaH - bh;
    const col = d.color || barColor || C.steel;
    slide.addShape("rect", {
      x: bx,
      y: by,
      w: barW,
      h: bh,
      fill: { color: col },
      line: { color: col, pt: 0 },
    });
    slide.addText(String(d.value), {
      x: bx,
      y: by - 0.15,
      w: barW,
      h: 0.15,
      fontSize: 7,
      color: C.textPri,
      fontFace: "Courier New",
      align: "center",
      margin: 0,
    });
    slide.addText(String(d.label).substring(0, 8), {
      x: bx,
      y: startY + barAreaH + 0.02,
      w: barW,
      h: 0.18,
      fontSize: 6.5,
      color: C.textMut,
      fontFace: "Courier New",
      align: "center",
      margin: 0,
    });
  });
}

function addPieChart(slide, data, opts) {
  const { x, y, w, h, title, colors } = opts;
  const labels = data.map((d) => d.label);
  const values = data.map((d) => d.value);
  const chartColors = colors || [C.steel, C.amber, C.teal, C.crim, C.slate];
  slide.addChart("doughnut", [{ name: "HC", labels, values }], {
    x,
    y,
    w,
    h,
    chartColors,
    showTitle: !!title,
    title: title || "",
    titleColor: C.textPri,
    titleFontFace: "Georgia",
    titleFontSize: 9,
    showLegend: true,
    legendPos: "b",
    legendFontSize: 7,
    legendColor: C.textSec,
    dataLabelColor: C.textPri,
    dataLabelFontSize: 8,
    showPercent: true,
    holeSize: 40,
    chartArea: { fill: { color: C.bgCard } },
  });
}

function addAgingBars(slide, data, opts) {
  const BUCKET_COLORS = {
    "<30 days": C.teal,
    "31-60 days": C.amber,
    "61-90 days": C.steel,
    ">90 days": C.crim,
  };
  const labeled = data.map((d) => ({ ...d, color: BUCKET_COLORS[d.label] || C.slate }));
  addVBarChart(slide, labeled, { ...opts, barColor: C.amber });
}

function addRMBars(slide, rmRows, x, y, w, h) {
  const maxBill = Math.max(...rmRows.map((r) => r.billablePct), 1);
  const barAreaW = w - 2.2;
  const rowH = Math.min((h - 0.35) / rmRows.length - 0.05, 0.2);
  const startY = y + 0.35;

  slide.addText("BILLABLE %", {
    x: x + 2.15,
    y,
    w: barAreaW * 0.6,
    h: 0.28,
    fontSize: 7.5,
    bold: true,
    color: C.textPri,
    fontFace: "Georgia",
    margin: 0,
  });

  rmRows.forEach((rm, i) => {
    const rowY = startY + i * (rowH + 0.05);
    const bw = Math.max((rm.billablePct / 100) * barAreaW, 0.04);
    const col = rm.billablePct >= 70 ? C.teal : rm.billablePct >= 50 ? C.amber : C.crim;
    slide.addText(String(rm.name).substring(0, 22), {
      x,
      y: rowY,
      w: 2.1,
      h: rowH,
      fontSize: 7,
      color: C.textSec,
      fontFace: "Courier New",
      align: "right",
      valign: "middle",
      margin: 0,
    });
    slide.addShape("rect", {
      x: x + 2.15,
      y: rowY,
      w: barAreaW,
      h: rowH,
      fill: { color: C.border },
      line: { color: C.border, pt: 0 },
    });
    slide.addShape("rect", {
      x: x + 2.15,
      y: rowY,
      w: bw,
      h: rowH,
      fill: { color: col },
      line: { color: col, pt: 0 },
    });
    slide.addText(`${rm.billablePct.toFixed(1)}%`, {
      x: x + 2.15 + bw + 0.04,
      y: rowY,
      w: 0.45,
      h: rowH,
      fontSize: 6.5,
      color: C.textPri,
      fontFace: "Courier New",
      valign: "middle",
      margin: 0,
    });
  });

  const lx = x + 2.15 + 0.7 * barAreaW;
  slide.addShape("line", {
    x: lx,
    y: startY - 0.05,
    w: 0,
    h: Math.min(rmRows.length * (rowH + 0.05), h - 0.3),
    line: { color: C.amber, pt: 1, dashType: "dash" },
  });
  slide.addText("70% target", {
    x: lx + 0.04,
    y: startY - 0.05,
    w: 0.7,
    h: 0.15,
    fontSize: 6,
    color: C.amber,
    fontFace: "Courier New",
    margin: 0,
  });
}

module.exports = {
  C,
  addCard,
  addSectionLabel,
  addHeader,
  addKPI,
  addHBarChart,
  addVBarChart,
  addPieChart,
  addAgingBars,
  addRMBars,
};
