const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

// Icon imports
const { FaEye, FaChartLine, FaDollarSign, FaCheckCircle, FaTrophy, FaUsers, FaArrowRight, FaBolt, FaShieldAlt, FaClock, FaLightbulb } = require("react-icons/fa");
const { MdLocalHospital, MdScience, MdTrendingUp, MdVisibility } = require("react-icons/md");
const { HiSparkles, HiLightningBolt } = require("react-icons/hi");

// ── COLORS ──
const C = {
  navy:      "0B1D3A",
  teal:      "0891B2",
  tealDark:  "065A82",
  tealLight: "67E8F9",
  white:     "FFFFFF",
  offWhite:  "F0F9FF",
  slate:     "64748B",
  slateLight:"94A3B8",
  dark:      "0F172A",
  gold:      "F59E0B",
  green:     "10B981",
  coral:     "F43F5E",
  purple:    "8B5CF6",
  cardBg:    "FFFFFF",
  chartBg:   "FFFFFF",
  lightBg:   "F8FAFC",
};

// ── FONTS ──
const TITLE_FONT = "Trebuchet MS";
const BODY_FONT  = "Calibri";

// ── HELPERS ──
function renderIconSvg(IconComponent, color = "#000000", size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
}

async function iconToBase64Png(IconComponent, color, size = 256) {
  const svg = renderIconSvg(IconComponent, color, size);
  const pngBuffer = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + pngBuffer.toString("base64");
}

const makeShadow = () => ({ type: "outer", color: "000000", blur: 8, offset: 2, angle: 135, opacity: 0.12 });

async function createGradientBg(w, h, colorTop, colorBottom) {
  const svg = `<svg width="${w}" height="${h}" xmlns="http://www.w3.org/2000/svg">
    <defs><linearGradient id="g" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#${colorTop}"/>
      <stop offset="100%" stop-color="#${colorBottom}"/>
    </linearGradient></defs>
    <rect width="${w}" height="${h}" fill="url(#g)"/>
  </svg>`;
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

async function createCircle(size, color) {
  const svg = `<svg width="${size}" height="${size}" xmlns="http://www.w3.org/2000/svg">
    <circle cx="${size/2}" cy="${size/2}" r="${size/2}" fill="#${color}"/>
  </svg>`;
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

async function main() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "InMode";
  pres.title = "Envision by InMode — Ophthalmology Platform";

  // Pre-render icons
  const icons = {};
  const iconList = [
    ["eye", FaEye, C.teal],
    ["chart", FaChartLine, C.teal],
    ["dollar", FaDollarSign, C.gold],
    ["check", FaCheckCircle, C.green],
    ["trophy", FaTrophy, C.gold],
    ["users", FaUsers, C.teal],
    ["arrow", FaArrowRight, C.white],
    ["bolt", FaBolt, C.tealLight],
    ["shield", FaShieldAlt, C.green],
    ["clock", FaClock, C.teal],
    ["bulb", FaLightbulb, C.gold],
    ["sparkle", HiSparkles, C.tealLight],
    ["science", MdScience, C.teal],
    ["trending", MdTrendingUp, C.green],
    ["hospital", MdLocalHospital, C.coral],
    ["eyeWhite", FaEye, C.white],
    ["checkWhite", FaCheckCircle, C.white],
    ["boltWhite", FaBolt, C.white],
    ["dollarWhite", FaDollarSign, C.white],
    ["chartWhite", FaChartLine, C.white],
    ["trendWhite", MdTrendingUp, C.white],
    ["usersWhite", FaUsers, C.white],
    ["shieldWhite", FaShieldAlt, C.white],
    ["sparkleWhite", HiSparkles, C.white],
    ["checkTeal", FaCheckCircle, C.teal],
    ["eyeDark", FaEye, C.navy],
    ["arrowTeal", FaArrowRight, C.teal],
  ];
  for (const [name, comp, color] of iconList) {
    icons[name] = await iconToBase64Png(comp, `#${color}`);
  }

  // Pre-render backgrounds
  const darkGradBg = await createGradientBg(1920, 1080, C.dark, C.navy);
  const tealCircle = await createCircle(200, C.teal);
  const navyCircle = await createCircle(200, C.navy);

  // ═══════════════════════════════════════════
  // SLIDE 1: TITLE
  // ═══════════════════════════════════════════
  let slide = pres.addSlide();
  slide.background = { data: darkGradBg };

  // Decorative shapes
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.08, h: 5.625, fill: { color: C.teal }
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.2, w: 10, h: 0.06, fill: { color: C.teal, transparency: 40 }
  });

  slide.addImage({ data: icons.eyeWhite, x: 0.6, y: 0.9, w: 0.7, h: 0.7 });
  slide.addText("ENVISION", {
    x: 1.5, y: 0.85, w: 7, h: 0.8,
    fontSize: 48, fontFace: TITLE_FONT, color: C.white, bold: true,
    charSpacing: 6, margin: 0
  });
  slide.addText("by InMode", {
    x: 1.5, y: 1.55, w: 4, h: 0.5,
    fontSize: 20, fontFace: BODY_FONT, color: C.tealLight, margin: 0
  });

  slide.addText("The Multi-Modality Platform\nfor Modern Ophthalmology", {
    x: 0.6, y: 2.6, w: 8, h: 1.2,
    fontSize: 28, fontFace: TITLE_FONT, color: C.white, lineSpacingMultiple: 1.3, margin: 0
  });

  slide.addText("RF + IPL + Fractional Microneedling  |  One Workstation  |  Three Revenue Streams", {
    x: 0.6, y: 4.0, w: 8.5, h: 0.5,
    fontSize: 14, fontFace: BODY_FONT, color: C.slateLight, margin: 0
  });

  slide.addText("Sales Playbook  |  Ophthalmology Edition", {
    x: 0.6, y: 5.0, w: 5, h: 0.35,
    fontSize: 11, fontFace: BODY_FONT, color: C.slate, margin: 0
  });

  // ═══════════════════════════════════════════
  // SLIDE 2: THE PROBLEM
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.lightBg };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addText("THE UNMET NEED IN OPHTHALMOLOGY", {
    x: 0.6, y: 0.15, w: 9, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  // Big stats row
  const stats = [
    { num: "16.4M", label: "Americans diagnosed\nwith dry eye disease", icon: icons.eye },
    { num: "50-70%", label: "Cataract patients with\npre-existing DED", icon: icons.hospital },
    { num: "33%", label: "Of all eye clinic visits\ninvolve dry eye complaints", icon: icons.users },
  ];
  stats.forEach((s, i) => {
    const x = 0.5 + i * 3.1;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.2, w: 2.8, h: 2.1,
      fill: { color: C.white }, shadow: makeShadow()
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.2, w: 2.8, h: 0.06, fill: { color: C.teal }
    });
    slide.addImage({ data: s.icon, x: x + 0.15, y: 1.4, w: 0.35, h: 0.35 });
    slide.addText(s.num, {
      x: x + 0.1, y: 1.85, w: 2.6, h: 0.6,
      fontSize: 36, fontFace: TITLE_FONT, color: C.teal, bold: true, margin: 0
    });
    slide.addText(s.label, {
      x: x + 0.1, y: 2.45, w: 2.6, h: 0.7,
      fontSize: 12, fontFace: BODY_FONT, color: C.slate, margin: 0
    });
  });

  // Pain points
  slide.addText("Why Current Solutions Fall Short", {
    x: 0.6, y: 3.6, w: 9, h: 0.45,
    fontSize: 16, fontFace: TITLE_FONT, color: C.navy, bold: true, margin: 0
  });

  const painPoints = [
    "Drops cost patients $2,000-$2,400/year with poor compliance",
    "Single-modality devices treat symptoms, not root causes",
    "No competitor combines medical + aesthetic in one platform",
  ];
  painPoints.forEach((p, i) => {
    slide.addImage({ data: icons.arrowTeal, x: 0.7, y: 4.15 + i * 0.42, w: 0.2, h: 0.2 });
    slide.addText(p, {
      x: 1.05, y: 4.1 + i * 0.42, w: 8.5, h: 0.35,
      fontSize: 13, fontFace: BODY_FONT, color: C.dark, margin: 0
    });
  });

  // ═══════════════════════════════════════════
  // SLIDE 3: MEET ENVISION — PLATFORM OVERVIEW
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.white };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addText("MEET ENVISION: THREE TECHNOLOGIES, ONE PLATFORM", {
    x: 0.6, y: 0.15, w: 9, h: 0.6,
    fontSize: 20, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  // Three handpiece cards
  const handpieces = [
    {
      name: "Forma-I",
      tech: "Bipolar Radiofrequency",
      color: C.teal,
      desc: "Controlled RF energy heats meibomian glands, liquefies clogged oils, and stimulates collagen remodeling",
      targets: ["MGD / Dry Eye", "Periorbital Tightening", "Collagen Stimulation"],
      icon: icons.boltWhite,
    },
    {
      name: "Lumecca-I",
      tech: "Intense Pulsed Light",
      color: C.purple,
      desc: "3x more energy in 500-600nm range vs. competitors. Regulates tear film and eliminates inflammation",
      targets: ["Ocular Rosacea", "Blepharitis / Demodex", "Telangiectasia"],
      icon: icons.sparkleWhite,
    },
    {
      name: "Morpheus8",
      tech: "Fractional RF Microneedling",
      color: C.gold,
      desc: "Subdermal tissue remodeling via fractional RF with microneedling. Deep collagen production for non-surgical lift",
      targets: ["Non-Surgical Bleph", "Lid Hooding / Laxity", "Fine Lines / Texture"],
      icon: icons.shieldWhite,
    },
  ];

  handpieces.forEach((hp, i) => {
    const x = 0.35 + i * 3.2;
    const w = 2.95;

    // Card bg
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.15, w, h: 4.1,
      fill: { color: C.offWhite }, shadow: makeShadow()
    });

    // Color header band
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.15, w, h: 1.0,
      fill: { color: hp.color }
    });
    slide.addImage({ data: hp.icon, x: x + 0.15, y: 1.3, w: 0.35, h: 0.35 });
    slide.addText(hp.name, {
      x: x + 0.55, y: 1.22, w: 2.2, h: 0.35,
      fontSize: 20, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
    });
    slide.addText(hp.tech, {
      x: x + 0.55, y: 1.6, w: 2.2, h: 0.35,
      fontSize: 10, fontFace: BODY_FONT, color: C.white, margin: 0
    });

    // Description
    slide.addText(hp.desc, {
      x: x + 0.15, y: 2.3, w: w - 0.3, h: 1.1,
      fontSize: 11, fontFace: BODY_FONT, color: C.dark, lineSpacingMultiple: 1.3, margin: 0
    });

    // Targets
    hp.targets.forEach((t, ti) => {
      slide.addImage({ data: icons.checkTeal, x: x + 0.15, y: 3.5 + ti * 0.45, w: 0.2, h: 0.2 });
      slide.addText(t, {
        x: x + 0.45, y: 3.45 + ti * 0.45, w: w - 0.65, h: 0.35,
        fontSize: 12, fontFace: BODY_FONT, color: C.dark, bold: true, margin: 0
      });
    });
  });

  // ═══════════════════════════════════════════
  // SLIDE 4: CLINICAL DATA
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.lightBg };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addText("CLINICAL EVIDENCE: MULTICENTER PROSPECTIVE STUDY", {
    x: 0.6, y: 0.15, w: 9, h: 0.6,
    fontSize: 20, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  // Study info badge
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.1, w: 4.2, h: 0.45,
    fill: { color: C.teal }
  });
  slide.addText("47 patients  |  3 North American centers  |  6-month follow-up", {
    x: 0.6, y: 1.12, w: 4, h: 0.4,
    fontSize: 11, fontFace: BODY_FONT, color: C.white, bold: true, margin: 0
  });

  // TBUT chart (bar)
  slide.addChart(pres.charts.BAR, [{
    name: "TBUT (seconds)",
    labels: ["Baseline", "1 Month", "3 Months", "6 Months"],
    values: [2.8, 6.3, 7.1, 7.1]
  }], {
    x: 0.4, y: 1.7, w: 4.5, h: 2.5, barDir: "col",
    showTitle: true, title: "Tear Break-Up Time",
    titleColor: C.navy, titleFontSize: 13, titleFontFace: TITLE_FONT,
    chartColors: [C.teal],
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    catAxisLabelColor: C.slate, catAxisLabelFontSize: 10,
    valAxisLabelColor: C.slate, valAxisLabelFontSize: 9,
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: C.navy,
    dataLabelFontSize: 11, dataLabelFontBold: true,
    showLegend: false,
  });

  // MGS chart (bar)
  slide.addChart(pres.charts.BAR, [{
    name: "MGS Score",
    labels: ["Baseline", "1 Month", "3 Months", "6 Months"],
    values: [5.6, 19.9, 24.7, 22.9]
  }], {
    x: 5.2, y: 1.7, w: 4.5, h: 2.5, barDir: "col",
    showTitle: true, title: "Meibomian Gland Score",
    titleColor: C.navy, titleFontSize: 13, titleFontFace: TITLE_FONT,
    chartColors: [C.purple],
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    catAxisLabelColor: C.slate, catAxisLabelFontSize: 10,
    valAxisLabelColor: C.slate, valAxisLabelFontSize: 9,
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: C.navy,
    dataLabelFontSize: 11, dataLabelFontBold: true,
    showLegend: false,
  });

  // Key result callouts
  const results = [
    { num: "+153%", label: "TBUT improvement at 6 months", color: C.teal },
    { num: "+309%", label: "Meibomian gland score improvement", color: C.purple },
    { num: "0", label: "Complications reported", color: C.green },
    { num: "80%", label: "Eyes showed CFS response", color: C.gold },
  ];
  results.forEach((r, i) => {
    const x = 0.5 + i * 2.35;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 4.4, w: 2.15, h: 0.95,
      fill: { color: C.white }, shadow: makeShadow()
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 4.4, w: 2.15, h: 0.05, fill: { color: r.color }
    });
    slide.addText(r.num, {
      x: x + 0.1, y: 4.48, w: 1.95, h: 0.4,
      fontSize: 22, fontFace: TITLE_FONT, color: r.color, bold: true, margin: 0
    });
    slide.addText(r.label, {
      x: x + 0.1, y: 4.88, w: 1.95, h: 0.4,
      fontSize: 9.5, fontFace: BODY_FONT, color: C.slate, margin: 0
    });
  });

  // Source
  slide.addText("Source: The Open Ophthalmology Journal — Multicenter Prospective Cohort Study, 2022", {
    x: 0.5, y: 5.35, w: 9, h: 0.2,
    fontSize: 8, fontFace: BODY_FONT, color: C.slateLight, italic: true, margin: 0
  });

  // ═══════════════════════════════════════════
  // SLIDE 5: GLAUCOMA SURGEONS
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.white };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addImage({ data: icons.eyeWhite, x: 0.5, y: 0.2, w: 0.4, h: 0.4 });
  slide.addText("FOR GLAUCOMA SURGEONS", {
    x: 1.05, y: 0.15, w: 8, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  slide.addText("Chronic topical medications destroy the ocular surface. Give your patients relief.", {
    x: 0.6, y: 1.1, w: 8.5, h: 0.5,
    fontSize: 15, fontFace: BODY_FONT, color: C.dark, italic: true, margin: 0
  });

  // Problem → Solution layout
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.8, w: 4.2, h: 2.8,
    fill: { color: "FEF2F2" }, shadow: makeShadow()
  });
  slide.addText("THE CHALLENGE", {
    x: 0.7, y: 1.95, w: 3.8, h: 0.35,
    fontSize: 14, fontFace: TITLE_FONT, color: C.coral, bold: true, margin: 0
  });
  const glaucomaProblems = [
    "BAK preservatives in drops cause chronic MGD",
    "Prostaglandin-induced periorbital changes",
    "Cumulative ocular surface toxicity",
    "Patient non-compliance with drop regimens",
    "Limited insurance-covered alternatives",
  ];
  glaucomaProblems.forEach((p, i) => {
    slide.addText([
      { text: "\u2022 ", options: { color: C.coral, bold: true } },
      { text: p, options: { color: C.dark } },
    ], {
      x: 0.7, y: 2.35 + i * 0.42, w: 3.8, h: 0.35,
      fontSize: 11.5, fontFace: BODY_FONT, margin: 0
    });
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.8, w: 4.2, h: 2.8,
    fill: { color: "F0FDF4" }, shadow: makeShadow()
  });
  slide.addText("THE ENVISION ANSWER", {
    x: 5.5, y: 1.95, w: 3.8, h: 0.35,
    fontSize: 14, fontFace: TITLE_FONT, color: C.green, bold: true, margin: 0
  });
  const glaucomaSolutions = [
    "Forma-I restores meibomian gland function",
    "Lumecca-I resolves lid margin inflammation",
    "Drug-free, in-office treatment pathway",
    "Cash-pay revenue alongside surgical billing",
    "Differentiates your practice from competitors",
  ];
  glaucomaSolutions.forEach((p, i) => {
    slide.addText([
      { text: "\u2713 ", options: { color: C.green, bold: true } },
      { text: p, options: { color: C.dark } },
    ], {
      x: 5.5, y: 2.35 + i * 0.42, w: 3.8, h: 0.35,
      fontSize: 11.5, fontFace: BODY_FONT, margin: 0
    });
  });

  // Bottom callout
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 4.85, w: 9, h: 0.55,
    fill: { color: C.teal }
  });
  slide.addText("KEY INSIGHT:  Your glaucoma patients are already suffering from iatrogenic dry eye. Envision turns that problem into a revenue opportunity.", {
    x: 0.7, y: 4.87, w: 8.6, h: 0.5,
    fontSize: 12, fontFace: BODY_FONT, color: C.white, margin: 0
  });

  // ═══════════════════════════════════════════
  // SLIDE 6: CATARACT / REFRACTIVE SURGEONS
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.white };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addImage({ data: icons.checkWhite, x: 0.5, y: 0.2, w: 0.4, h: 0.4 });
  slide.addText("FOR CATARACT & REFRACTIVE SURGEONS", {
    x: 1.05, y: 0.15, w: 8.5, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  slide.addText("Optimized ocular surface = accurate biometry = better outcomes = happier patients.", {
    x: 0.6, y: 1.05, w: 9, h: 0.5,
    fontSize: 15, fontFace: BODY_FONT, color: C.dark, italic: true, margin: 0
  });

  // Process flow — horizontal
  const flowSteps = [
    { step: "1", title: "Pre-Op\nOptimize", desc: "Treat DED before\nbiometric readings", color: C.teal },
    { step: "2", title: "Accurate\nBiometry", desc: "Stable keratometry\n& topography", color: C.tealDark },
    { step: "3", title: "Better IOL\nCalculation", desc: "Right lens power\nevery time", color: C.purple },
    { step: "4", title: "Post-Op\nComfort", desc: "Manage surgery-\ninduced DED", color: C.green },
  ];

  flowSteps.forEach((fs, i) => {
    const x = 0.5 + i * 2.4;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.75, w: 2.1, h: 2.2,
      fill: { color: C.offWhite }, shadow: makeShadow()
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.75, w: 2.1, h: 0.05, fill: { color: fs.color }
    });
    // Step number circle
    slide.addShape(pres.shapes.OVAL, {
      x: x + 0.75, y: 1.95, w: 0.55, h: 0.55,
      fill: { color: fs.color }
    });
    slide.addText(fs.step, {
      x: x + 0.75, y: 1.95, w: 0.55, h: 0.55,
      fontSize: 18, fontFace: TITLE_FONT, color: C.white, bold: true,
      align: "center", valign: "middle", margin: 0
    });
    slide.addText(fs.title, {
      x: x + 0.1, y: 2.6, w: 1.9, h: 0.6,
      fontSize: 14, fontFace: TITLE_FONT, color: C.navy, bold: true,
      align: "center", margin: 0
    });
    slide.addText(fs.desc, {
      x: x + 0.1, y: 3.2, w: 1.9, h: 0.6,
      fontSize: 11, fontFace: BODY_FONT, color: C.slate,
      align: "center", margin: 0
    });

    // Arrow between steps
    if (i < 3) {
      slide.addImage({ data: icons.arrowTeal, x: x + 2.15, y: 2.6, w: 0.2, h: 0.2 });
    }
  });

  // Bottom impact stats
  const catStats = [
    { num: "50-70%", label: "Cataract patients have DED", icon: icons.hospital },
    { num: "$2K+", label: "Annual drop cost avoided", icon: icons.dollar },
    { num: "15-30min", label: "Treatment time per session", icon: icons.clock },
  ];
  catStats.forEach((cs, i) => {
    const x = 0.5 + i * 3.2;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 4.25, w: 2.9, h: 1.1,
      fill: { color: C.navy }
    });
    slide.addImage({ data: cs.icon === icons.hospital ? icons.hospital : cs.icon === icons.dollar ? icons.dollarWhite : icons.checkWhite,
      x: x + 0.15, y: 4.4, w: 0.3, h: 0.3 });
    slide.addText(cs.num, {
      x: x + 0.55, y: 4.35, w: 2.2, h: 0.4,
      fontSize: 22, fontFace: TITLE_FONT, color: C.tealLight, bold: true, margin: 0
    });
    slide.addText(cs.label, {
      x: x + 0.55, y: 4.75, w: 2.2, h: 0.4,
      fontSize: 11, fontFace: BODY_FONT, color: C.slateLight, margin: 0
    });
  });

  // ═══════════════════════════════════════════
  // SLIDE 7: OCULOPLASTIC SURGEONS
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.white };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addImage({ data: icons.sparkleWhite, x: 0.5, y: 0.2, w: 0.4, h: 0.4 });
  slide.addText("FOR OCULOPLASTIC SURGEONS", {
    x: 1.05, y: 0.15, w: 8, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  slide.addText("Capture the aesthetic-curious patient before they walk into a med spa.", {
    x: 0.6, y: 1.05, w: 9, h: 0.45,
    fontSize: 15, fontFace: BODY_FONT, color: C.dark, italic: true, margin: 0
  });

  // Three modality cards for oculoplastic
  const oculoCards = [
    {
      title: "Morpheus8",
      subtitle: "Non-Surgical Blepharoplasty",
      benefits: [
        "Tightens upper lid hooding",
        "Reduces lower lid laxity & crepey skin",
        "Deep dermal collagen stimulation",
        "3 sessions, 4-6 weeks apart",
      ],
      color: C.gold,
    },
    {
      title: "Forma-I",
      subtitle: "Periorbital Skin Tightening",
      benefits: [
        "RF-stimulated collagen remodeling",
        "Improves skin elasticity around eyes",
        "Comfortable, no-downtime treatment",
        "Ideal maintenance between procedures",
      ],
      color: C.teal,
    },
    {
      title: "Lumecca-I",
      subtitle: "Periocular Rejuvenation",
      benefits: [
        "Treats pigmentation & sun damage",
        "Eliminates vascular lesions",
        "Addresses ocular rosacea",
        "Visible results in 1-2 sessions",
      ],
      color: C.purple,
    },
  ];

  oculoCards.forEach((oc, i) => {
    const x = 0.35 + i * 3.2;
    const w = 2.95;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.65, w, h: 3.0,
      fill: { color: C.offWhite }, shadow: makeShadow()
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.65, w, h: 0.05, fill: { color: oc.color }
    });
    slide.addText(oc.title, {
      x: x + 0.15, y: 1.8, w: w - 0.3, h: 0.35,
      fontSize: 18, fontFace: TITLE_FONT, color: oc.color, bold: true, margin: 0
    });
    slide.addText(oc.subtitle, {
      x: x + 0.15, y: 2.15, w: w - 0.3, h: 0.3,
      fontSize: 11, fontFace: BODY_FONT, color: C.slate, italic: true, margin: 0
    });
    oc.benefits.forEach((b, bi) => {
      slide.addImage({ data: icons.checkTeal, x: x + 0.15, y: 2.6 + bi * 0.42, w: 0.18, h: 0.18 });
      slide.addText(b, {
        x: x + 0.4, y: 2.55 + bi * 0.42, w: w - 0.6, h: 0.35,
        fontSize: 11.5, fontFace: BODY_FONT, color: C.dark, margin: 0
      });
    });
  });

  // Bottom callout
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 4.9, w: 9, h: 0.55,
    fill: { color: C.gold }
  });
  slide.addText("POSITIONING:  \"Surgery-adjacent outcomes with minimized downtime\" — expand your service menu without expanding your OR schedule.", {
    x: 0.7, y: 4.92, w: 8.6, h: 0.5,
    fontSize: 12, fontFace: BODY_FONT, color: C.dark, bold: false, margin: 0
  });

  // ═══════════════════════════════════════════
  // SLIDE 8: COMPETITIVE LANDSCAPE
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.lightBg };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addText("COMPETITIVE LANDSCAPE", {
    x: 0.6, y: 0.15, w: 9, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  // Comparison table
  const tableHeader = [
    { text: "Feature", options: { fill: { color: C.navy }, color: C.white, bold: true, fontSize: 11, fontFace: TITLE_FONT, align: "left" } },
    { text: "Envision", options: { fill: { color: C.teal }, color: C.white, bold: true, fontSize: 11, fontFace: TITLE_FONT, align: "center" } },
    { text: "LipiFlow", options: { fill: { color: C.slate }, color: C.white, bold: true, fontSize: 11, fontFace: TITLE_FONT, align: "center" } },
    { text: "TearCare", options: { fill: { color: C.slate }, color: C.white, bold: true, fontSize: 11, fontFace: TITLE_FONT, align: "center" } },
    { text: "OptiLight", options: { fill: { color: C.slate }, color: C.white, bold: true, fontSize: 11, fontFace: TITLE_FONT, align: "center" } },
  ];

  const cellOpts = (isEnvision = false) => ({
    fontSize: 10.5,
    fontFace: BODY_FONT,
    color: C.dark,
    align: isEnvision ? "center" : "center",
    fill: { color: isEnvision ? "E0F7FA" : C.white },
  });

  const yesOpts = (isEnvision = false) => ({
    ...cellOpts(isEnvision),
    color: C.green,
    bold: true,
  });

  const noOpts = (isEnvision = false) => ({
    ...cellOpts(isEnvision),
    color: C.coral,
  });

  const tableRows = [
    tableHeader,
    [
      { text: "Technology", options: { ...cellOpts(), align: "left", bold: true } },
      { text: "RF + IPL + Micro", options: yesOpts(true) },
      { text: "Thermal Pulse", options: cellOpts() },
      { text: "Thermal Pulse", options: cellOpts() },
      { text: "IPL Only", options: cellOpts() },
    ],
    [
      { text: "Modalities", options: { ...cellOpts(), align: "left", bold: true } },
      { text: "3-in-1", options: yesOpts(true) },
      { text: "Single", options: cellOpts() },
      { text: "Single", options: cellOpts() },
      { text: "Single", options: cellOpts() },
    ],
    [
      { text: "Treats MGD", options: { ...cellOpts(), align: "left", bold: true } },
      { text: "\u2713 Yes", options: yesOpts(true) },
      { text: "\u2713 Yes", options: yesOpts() },
      { text: "\u2713 Yes", options: yesOpts() },
      { text: "Indirect", options: cellOpts() },
    ],
    [
      { text: "Treats Rosacea", options: { ...cellOpts(), align: "left", bold: true } },
      { text: "\u2713 Yes", options: yesOpts(true) },
      { text: "\u2717 No", options: noOpts() },
      { text: "\u2717 No", options: noOpts() },
      { text: "\u2713 Yes", options: yesOpts() },
    ],
    [
      { text: "Treats Demodex", options: { ...cellOpts(), align: "left", bold: true } },
      { text: "\u2713 Yes", options: yesOpts(true) },
      { text: "\u2717 No", options: noOpts() },
      { text: "\u2717 No", options: noOpts() },
      { text: "\u2713 Yes", options: yesOpts() },
    ],
    [
      { text: "Aesthetics", options: { ...cellOpts(), align: "left", bold: true } },
      { text: "\u2713 Yes", options: yesOpts(true) },
      { text: "\u2717 No", options: noOpts() },
      { text: "\u2717 No", options: noOpts() },
      { text: "\u2717 No", options: noOpts() },
    ],
    [
      { text: "Cost/Session", options: { ...cellOpts(), align: "left", bold: true } },
      { text: "~$500", options: yesOpts(true) },
      { text: "~$900", options: cellOpts() },
      { text: "$600-700", options: cellOpts() },
      { text: "~$400", options: cellOpts() },
    ],
  ];

  slide.addTable(tableRows, {
    x: 0.4, y: 1.15, w: 9.2,
    colW: [1.8, 1.85, 1.85, 1.85, 1.85],
    border: { pt: 0.5, color: "E2E8F0" },
    rowH: [0.45, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42],
    margin: [3, 6, 3, 6],
  });

  // Bottom insight
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.4, y: 4.75, w: 9.2, h: 0.65,
    fill: { color: C.navy }
  });
  slide.addImage({ data: icons.trendWhite, x: 0.6, y: 4.87, w: 0.35, h: 0.35 });
  slide.addText("Envision is the ONLY platform that generates both medical and aesthetic revenue from a single device.", {
    x: 1.1, y: 4.82, w: 8.3, h: 0.5,
    fontSize: 13, fontFace: BODY_FONT, color: C.white, bold: true, margin: 0
  });

  // ═══════════════════════════════════════════
  // SLIDE 9: ROI & REVENUE MODEL
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.white };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addImage({ data: icons.dollarWhite, x: 0.5, y: 0.2, w: 0.4, h: 0.4 });
  slide.addText("ROI: THE BUSINESS CASE FOR ENVISION", {
    x: 1.05, y: 0.15, w: 8, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  // Revenue chart
  slide.addChart(pres.charts.BAR, [{
    name: "Conservative (5 pts/wk)",
    labels: ["Year 1", "Year 2", "Year 3"],
    values: [130000, 165000, 200000]
  }, {
    name: "Moderate (10 pts/wk)",
    labels: ["Year 1", "Year 2", "Year 3"],
    values: [260000, 330000, 400000]
  }], {
    x: 0.4, y: 1.1, w: 5.5, h: 3.2, barDir: "col",
    showTitle: true, title: "Projected Treatment Revenue",
    titleColor: C.navy, titleFontSize: 13, titleFontFace: TITLE_FONT,
    chartColors: [C.teal, C.gold],
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    catAxisLabelColor: C.slate, catAxisLabelFontSize: 10,
    valAxisLabelColor: C.slate, valAxisLabelFontSize: 9,
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: C.navy,
    dataLabelFontSize: 9, dataLabelFontBold: true,
    showLegend: true, legendPos: "b", legendFontSize: 9,
    valAxisNumFmt: "$#,##0",
  });

  // Revenue breakdown cards
  const revCards = [
    { title: "$400-700", sub: "Per Session", desc: "Cash-pay, no\ninsurance hassle" },
    { title: "$2,000", sub: "Per Patient", desc: "4-session initial\nprotocol" },
    { title: "$500-1K", sub: "Annual Maint.", desc: "Recurring revenue\nper patient/year" },
    { title: "80%", sub: "Gross Margin", desc: "InMode platform\nprofitability" },
  ];
  revCards.forEach((rc, i) => {
    const x = 6.2;
    const y = 1.1 + i * 0.95;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 3.5, h: 0.8,
      fill: { color: C.offWhite }, shadow: makeShadow()
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 0.06, h: 0.8, fill: { color: C.teal }
    });
    slide.addText(rc.title, {
      x: x + 0.2, y: y + 0.05, w: 1.3, h: 0.35,
      fontSize: 20, fontFace: TITLE_FONT, color: C.teal, bold: true, margin: 0
    });
    slide.addText(rc.sub, {
      x: x + 0.2, y: y + 0.4, w: 1.3, h: 0.3,
      fontSize: 10, fontFace: BODY_FONT, color: C.slate, margin: 0
    });
    slide.addText(rc.desc, {
      x: x + 1.7, y: y + 0.1, w: 1.6, h: 0.6,
      fontSize: 10, fontFace: BODY_FONT, color: C.dark, margin: 0
    });
  });

  // vs Drops callout
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.4, y: 4.55, w: 9.2, h: 0.85,
    fill: { color: C.offWhite }, shadow: makeShadow()
  });
  slide.addText("PATIENT VALUE PROP", {
    x: 0.6, y: 4.6, w: 2.5, h: 0.3,
    fontSize: 11, fontFace: TITLE_FONT, color: C.teal, bold: true, margin: 0
  });
  slide.addText("Rx drops cost patients $2,000-$2,400/year indefinitely. Envision's $2,000 initial course is a one-time investment that treats the root cause. Maintenance visits of $500-1K/year provide ongoing relief at a fraction of the cost.", {
    x: 0.6, y: 4.9, w: 8.8, h: 0.4,
    fontSize: 11, fontFace: BODY_FONT, color: C.dark, margin: 0
  });

  // ═══════════════════════════════════════════
  // SLIDE 10: MARKET OPPORTUNITY
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.lightBg };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addImage({ data: icons.chartWhite, x: 0.5, y: 0.2, w: 0.4, h: 0.4 });
  slide.addText("MARKET OPPORTUNITY", {
    x: 1.05, y: 0.15, w: 8, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  // Market growth chart
  slide.addChart(pres.charts.BAR, [{
    name: "Aesthetic Ophthalmology Device Market ($B)",
    labels: ["2024", "2026", "2028", "2030"],
    values: [2.9, 3.3, 3.9, 4.5]
  }], {
    x: 0.4, y: 1.1, w: 5.0, h: 3.0, barDir: "col",
    showTitle: true, title: "Market Growth (7.5% CAGR)",
    titleColor: C.navy, titleFontSize: 13, titleFontFace: TITLE_FONT,
    chartColors: [C.teal],
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    catAxisLabelColor: C.slate, catAxisLabelFontSize: 10,
    valAxisLabelColor: C.slate, valAxisLabelFontSize: 9,
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: C.navy,
    dataLabelFontSize: 11, dataLabelFontBold: true,
    showLegend: false,
    valAxisNumFmt: "$#.0B",
  });

  // Market drivers
  const drivers = [
    { num: "$2.9B", label: "Current market size\n(aesthetic ophthalmology devices)", icon: icons.chart },
    { num: "7.5%", label: "CAGR through 2030\n(fastest-growing med device segment)", icon: icons.trending },
    { num: "12.8%", label: "CAGR of broader\nmedical aesthetics market", icon: icons.bolt },
  ];
  drivers.forEach((d, i) => {
    const x = 5.7;
    const y = 1.15 + i * 1.0;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 3.9, h: 0.85,
      fill: { color: C.white }, shadow: makeShadow()
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 0.06, h: 0.85, fill: { color: C.teal }
    });
    slide.addImage({ data: d.icon, x: x + 0.2, y: y + 0.15, w: 0.3, h: 0.3 });
    slide.addText(d.num, {
      x: x + 0.65, y: y + 0.05, w: 1.3, h: 0.35,
      fontSize: 22, fontFace: TITLE_FONT, color: C.teal, bold: true, margin: 0
    });
    slide.addText(d.label, {
      x: x + 2.0, y: y + 0.08, w: 1.8, h: 0.7,
      fontSize: 10, fontFace: BODY_FONT, color: C.dark, margin: 0
    });
  });

  // Demand drivers
  slide.addText("DEMAND DRIVERS", {
    x: 0.6, y: 4.3, w: 2, h: 0.35,
    fontSize: 13, fontFace: TITLE_FONT, color: C.navy, bold: true, margin: 0
  });
  const demandDrivers = [
    "Aging population increasing DED prevalence",
    "Smartphone use driving younger patient demand",
    "Patient preference shifting to non-invasive procedures",
    "Insurance fatigue pushing cash-pay ophthalmology services",
  ];
  demandDrivers.forEach((dd, i) => {
    const x = 0.5 + (i % 2) * 4.7;
    const y = 4.7 + Math.floor(i / 2) * 0.38;
    slide.addImage({ data: icons.arrowTeal, x, y: y + 0.05, w: 0.18, h: 0.18 });
    slide.addText(dd, {
      x: x + 0.25, y, w: 4.2, h: 0.32,
      fontSize: 11, fontFace: BODY_FONT, color: C.dark, margin: 0
    });
  });

  // ═══════════════════════════════════════════
  // SLIDE 11: OBJECTION HANDLING
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { color: C.white };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.navy }
  });
  slide.addImage({ data: icons.shieldWhite, x: 0.5, y: 0.2, w: 0.4, h: 0.4 });
  slide.addText("HANDLING OBJECTIONS", {
    x: 1.05, y: 0.15, w: 8, h: 0.6,
    fontSize: 22, fontFace: TITLE_FONT, color: C.white, bold: true, margin: 0
  });

  const objections = [
    {
      q: "\"We already have LipiFlow / TearCare.\"",
      a: "Those are single-modality thermal devices. Envision adds IPL for rosacea/Demodex AND Morpheus8 for aesthetics. You're adding two revenue streams they can't touch.",
    },
    {
      q: "\"My patients can't afford cash-pay treatments.\"",
      a: "Their patients already spend $2,000-$2,400/year on drops. Envision's 4-session course costs the same but treats the root cause. Frame it as a cost-saving investment.",
    },
    {
      q: "\"I'm a surgeon, not an aesthetics provider.\"",
      a: "You don't need to market aesthetics. Forma-I and Lumecca-I are medical dry eye treatments. Morpheus8 is optional upside when patients ask about lid rejuvenation.",
    },
    {
      q: "\"Where's the FDA dry eye clearance?\"",
      a: "Individual technologies have 510(k) clearance. Dedicated dry eye indication studies are underway with results expected by late 2026. Early movers build patient volume now.",
    },
  ];

  objections.forEach((obj, i) => {
    const y = 1.1 + i * 1.1;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.5, y, w: 9, h: 0.95,
      fill: { color: i % 2 === 0 ? C.offWhite : C.white }, shadow: makeShadow()
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.5, y, w: 0.06, h: 0.95, fill: { color: C.coral }
    });
    slide.addText(obj.q, {
      x: 0.75, y: y + 0.05, w: 8.5, h: 0.3,
      fontSize: 12, fontFace: TITLE_FONT, color: C.coral, bold: true, italic: true, margin: 0
    });
    slide.addText(obj.a, {
      x: 0.75, y: y + 0.38, w: 8.5, h: 0.5,
      fontSize: 11, fontFace: BODY_FONT, color: C.dark, margin: 0
    });
  });

  // ═══════════════════════════════════════════
  // SLIDE 12: CLOSING / CTA
  // ═══════════════════════════════════════════
  slide = pres.addSlide();
  slide.background = { data: darkGradBg };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.08, h: 5.625, fill: { color: C.teal }
  });

  slide.addImage({ data: icons.eyeWhite, x: 0.6, y: 0.7, w: 0.6, h: 0.6 });
  slide.addText("ENVISION", {
    x: 1.35, y: 0.7, w: 5, h: 0.6,
    fontSize: 36, fontFace: TITLE_FONT, color: C.white, bold: true,
    charSpacing: 5, margin: 0
  });

  slide.addText("One Platform. Three Subspecialties.\nUnlimited Growth Potential.", {
    x: 0.6, y: 1.7, w: 8, h: 1.0,
    fontSize: 26, fontFace: TITLE_FONT, color: C.tealLight, lineSpacingMultiple: 1.4, margin: 0
  });

  // Three columns recap
  const recap = [
    { title: "Glaucoma", desc: "Treat iatrogenic dry eye.\nNew cash-pay revenue.", color: C.teal },
    { title: "Cataract/Refractive", desc: "Optimize surfaces.\nBetter outcomes.", color: C.purple },
    { title: "Oculoplastic", desc: "Non-surgical aesthetics.\nCapture new patients.", color: C.gold },
  ];
  recap.forEach((r, i) => {
    const x = 0.6 + i * 3.1;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 3.0, w: 2.8, h: 1.2,
      fill: { color: C.navy }
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 3.0, w: 2.8, h: 0.05, fill: { color: r.color }
    });
    slide.addText(r.title, {
      x: x + 0.15, y: 3.15, w: 2.5, h: 0.35,
      fontSize: 15, fontFace: TITLE_FONT, color: r.color, bold: true, margin: 0
    });
    slide.addText(r.desc, {
      x: x + 0.15, y: 3.5, w: 2.5, h: 0.6,
      fontSize: 11, fontFace: BODY_FONT, color: C.slateLight, margin: 0
    });
  });

  slide.addText("Ready to bring Envision to your territory?", {
    x: 0.6, y: 4.55, w: 6, h: 0.45,
    fontSize: 18, fontFace: TITLE_FONT, color: C.white, margin: 0
  });

  slide.addText("Contact your Regional Sales Director  |  inmodemd.com/envision", {
    x: 0.6, y: 5.0, w: 6, h: 0.35,
    fontSize: 12, fontFace: BODY_FONT, color: C.slateLight, margin: 0
  });

  // ── SAVE ──
  const outputPath = "/Users/cbdconsultingllc/Desktop/envision-pitch-deck/Envision-Ophthalmology-Pitch-Deck.pptx";
  await pres.writeFile({ fileName: outputPath });
  console.log(`\n✅ Presentation saved to: ${outputPath}`);
}

main().catch(err => { console.error(err); process.exit(1); });
