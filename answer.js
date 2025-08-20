// Copyright (c) OpenAI. All rights reserved.
//
// This file builds a professional multi‑slide presentation for a pricing strategy review.
// It leverages the PptxGenJS library and font‑awesome icons to create visual charts,
// tables and infographics. Each slide has a citation line at the bottom linking back
// to the research used to inform the content. The overall theme is clean, modern
// and light, with an accent colour used sparingly to draw attention to key areas.

const path = require("path");
const fs = require("fs");
const { imageSize } = require("image-size");
const pptxgen = require("pptxgenjs");
const { icon } = require("@fortawesome/fontawesome-svg-core");
const {
  faShieldAlt,
  faFileContract,
  faClock,
  faChartBar,
  faDatabase,
  faCloud,
  faCheckCircle,
  faTimesCircle,
  faBalanceScale,
} = require("@fortawesome/free-solid-svg-icons");
const sharp = require("sharp");

/*
 * Slide and typography constants. These follow the light theme used in the
 * provided template. You can adjust colours here if you need to tweak the
 * look and feel of the deck.
 */
const SLIDE_HEIGHT = 5.625; // inches
const SLIDE_WIDTH = (SLIDE_HEIGHT / 9) * 16; // 10 inches
const BULLET_INDENT = 15;
const FONT_FACE = "Arial";
const FONT_SIZE = {
  PRESENTATION_TITLE: 40,
  PRESENTATION_SUBTITLE: 14,
  SLIDE_TITLE: 22,
  DATE: 10,
  SECTION_TITLE: 16,
  TEXT: 12,
  DETAIL: 8,
  CITATION: 6,
  SUBHEADER: 18,
};

// Precompute citation line height based on the citation font size. Each slide will
// reserve this amount of vertical space at the bottom for footnotes.
function calcTextBoxHeight(fontSize, lines = 1, leading = 1.2, padding = 0.15) {
  const lineHeightIn = (fontSize / 72) * leading;
  return lines * lineHeightIn + padding;
}
const CITATION_HEIGHT = calcTextBoxHeight(FONT_SIZE.CITATION);

// Colour palette. Keep the palette restrained: a primary navy for text, an accent
// blue for highlights and a few neutrals for backgrounds. These colours are all
// hexadecimal strings without the leading '#'.
const COLOURS = {
  primary: "030A18", // dark navy for text
  accent: "2F70AF", // rich blue for highlights
  lightBg: "F9FAFC", // very light background
  panelBg: "F0F4F7", // slightly darker panel background
  chartBar1: "2F70AF", // adoption bar
  chartBar2: "769ECB", // bookings bar
  chartBar3: "BFD5EA", // peers bar
  success: "347D39", // green for positive metrics
  warning: "A05A2C", // amber for caution
  danger: "B83A3A", // red for risks
};

// Utility caches for image sizing. Reuse calculations when cropping or containing
// images to avoid repeated disk reads.
const imageInfoCache = new Map();
function getImageDimensions(imgPath) {
  if (imageInfoCache.has(imgPath)) return imageInfoCache.get(imgPath);
  const dimensions = imageSize(fs.readFileSync(imgPath));
  imageInfoCache.set(imgPath, {
    width: dimensions.width,
    height: dimensions.height,
    aspectRatio: dimensions.width / dimensions.height,
  });
  return imageInfoCache.get(imgPath);
}
function imageSizingContain(imgPath, x, y, w, h) {
  const { aspectRatio } = getImageDimensions(imgPath);
  const boxAspect = w / h;
  const w2 = aspectRatio >= boxAspect ? w : h * aspectRatio;
  const h2 = aspectRatio >= boxAspect ? w2 / aspectRatio : h;
  return { x: x + (w - w2) / 2, y: y + (h - h2) / 2, w: w2, h: h2 };
}
function imageSizingCrop(imgPath, x, y, w, h) {
  const { aspectRatio } = getImageDimensions(imgPath);
  const boxAspect = w / h;
  let cx, cy, cw, ch;
  if (aspectRatio >= boxAspect) {
    cw = boxAspect / aspectRatio;
    ch = 1;
    cx = (1 - cw) / 2;
    cy = 0;
  } else {
    cw = 1;
    ch = aspectRatio / boxAspect;
    cx = 0;
    cy = (1 - ch) / 2;
  }
  let virtualW = w / cw;
  let virtualH = virtualW / aspectRatio;
  const eps = 1e-6;
  if (Math.abs(virtualH * ch - h) > eps) {
    virtualH = h / ch;
    virtualW = virtualH * aspectRatio;
  }
  return {
    x,
    y,
    w: virtualW,
    h: virtualH,
    sizing: { type: "crop", x: cx * virtualW, y: cy * virtualH, w, h },
  };
}

// Define the list of research citations. Each key maps to the tether ID string from
// the research. When adding footnotes to a slide, reference one of these keys.
const CITATIONS = {
  market: "【998441648579237†L203-L207】",
  azure: "【511190648306301†L151-L161】",
  aws: "【548450776528040†L91-L108】",
  gcp: "【29644524166865†L182-L223】",
  ociAllow: "【90051276030709†L101-L114】",
  ociCompute: "【90051276030709†L185-L188】",
};

// Helper to convert an svg icon into a PNG buffer. Icons are coloured on demand
// according to our colour palette. We use sharp for the conversion.
async function svgToPngBuffer(svgString) {
  return await sharp(Buffer.from(svgString)).png().toBuffer();
}
async function getIconPng(faIcon, colour) {
  const svg = icon(faIcon, { styles: { color: `#${colour}` } }).html.join("");
  const pngBuffer = await svgToPngBuffer(svg);
  return `data:image/png;base64,${pngBuffer.toString("base64")}`;
}

// Build the presentation asynchronously. This function constructs each slide
// sequentially, assembling complex layouts with charts, shapes, icons and text.
async function buildPresentation() {
  const pptx = new pptxgen();
  pptx.defineLayout({ name: "16x9", width: SLIDE_WIDTH, height: SLIDE_HEIGHT });
  pptx.layout = "16x9";

  // Preload icons into PNG data URIs to avoid re‑encoding on each slide.
  const icons = {};
  icons.shield = await getIconPng(faShieldAlt, COLOURS.accent);
  icons.file = await getIconPng(faFileContract, COLOURS.accent);
  icons.clock = await getIconPng(faClock, COLOURS.accent);
  icons.chart = await getIconPng(faChartBar, COLOURS.accent);
  icons.db = await getIconPng(faDatabase, COLOURS.accent);
  icons.cloud = await getIconPng(faCloud, COLOURS.accent);
  icons.check = await getIconPng(faCheckCircle, COLOURS.success);
  icons.cross = await getIconPng(faTimesCircle, COLOURS.danger);
  icons.balance = await getIconPng(faBalanceScale, COLOURS.accent);

  // Keep track of citation numbers as we build slides. Each call to addFootnotes
  // will consume the next available numbers from this counter.
  let citationCounter = 1;
  function addFootnotes(slide, keys) {
    // keys: array of keys from CITATIONS (e.g., ['market','azure'])
    const runs = [];
    keys.forEach((key) => {
      const num = citationCounter++;
      runs.push({
        text: `[${num}]`,
        options: {
          fontSize: FONT_SIZE.CITATION,
          color: COLOURS.primary,
          underline: true,
          hyperlink: { url: CITATIONS[key] },
        },
      });
      runs.push({ text: " ", options: { fontSize: FONT_SIZE.CITATION } });
    });
    slide.addText(runs, {
      x: 0.5,
      y: SLIDE_HEIGHT - CITATION_HEIGHT + 0.05,
      w: SLIDE_WIDTH - 1,
      h: CITATION_HEIGHT,
      margin: 0,
    });
  }

  // Path to the decorative network background image generated earlier. Ensure
  // it resides in the same directory as this script. If you change the name
  // here, update the corresponding file in the container accordingly.
  const networkImg = path.join(__dirname, "867a18f8-a15c-4441-8055-5a749016ef5c.png");

  /**
   * Slide 1: Title slide
   * The first slide introduces the deck with a strong title, a succinct subtitle
   * and the date of the meeting. A modern network image is cropped on the
   * right to visually anchor the subject of security and connectivity.
   */
  {
    const slide = pptx.addSlide();
    // Background fill
    slide.background = { color: COLOURS.lightBg };
    // Left panel for text
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: SLIDE_WIDTH * 0.55,
      h: SLIDE_HEIGHT,
      fill: { color: COLOURS.lightBg },
      line: { color: COLOURS.lightBg },
    });
    // Insert the network image on the right, cropping to fill the space
    slide.addImage({
      path: networkImg,
      ...imageSizingCrop(networkImg, SLIDE_WIDTH * 0.55, 0, SLIDE_WIDTH * 0.45, SLIDE_HEIGHT),
    });
    // Title text
    slide.addText(
      [
        { text: "Data Safe Pricing Strategy", options: { fontSize: FONT_SIZE.PRESENTATION_TITLE, color: COLOURS.primary, bold: true } },
      ],
      {
        x: 0.5,
        y: 1.7,
        w: SLIDE_WIDTH * 0.5 - 1,
        h: 1.0,
        align: 'left',
        valign: 'middle',
        wrap: true,
      },
    );
    // Subtitle
    slide.addText(
      [
        { text: "Aligning adoption and revenue", options: { fontSize: FONT_SIZE.PRESENTATION_SUBTITLE, color: COLOURS.accent, italic: true } },
      ],
      {
        x: 0.5,
        y: 2.8,
        w: SLIDE_WIDTH * 0.5 - 1,
        h: 0.5,
        align: 'left',
        valign: 'middle',
        wrap: true,
      },
    );
    // Date – tomorrow's date relative to the schedule
    const dateStr = 'August 21, 2025';
    slide.addText(
      [
        { text: dateStr, options: { fontSize: FONT_SIZE.DATE, color: COLOURS.primary, italic: true } },
      ],
      {
        x: 0.5,
        y: 4.6,
        w: 4,
        h: 0.4,
      },
    );
    // Footer citation: provide a general market context
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 2: Executive Summary & Decision Ask
   * Summarises the problem (adoption is racing while revenue is flat), outlines
   * the change we propose and asks executives to approve a recommended option.
   * A simple flow diagram and a bar chart illustrate the before/after and
   * relative scale of adoption vs revenue.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    // Title
    slide.addText(
      [{ text: 'Executive Summary & Decision Ask', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Flow diagram – Now ➜ Proposed
    const flowY = 1.2;
    const boxW = 2.2;
    const boxH = 0.5;
    const startX = 0.5;
    // Now box
    slide.addShape(pptx.ShapeType.roundRect, {
      x: startX,
      y: flowY,
      w: boxW,
      h: boxH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.1,
    });
    slide.addText(
      [
        { text: 'Now', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } },
        { text: '\nAdoption ↑\nRevenue ↓', options: { fontSize: FONT_SIZE.DETAIL, color: COLOURS.primary } },
      ],
      { x: startX + 0.05, y: flowY + 0.05, w: boxW - 0.1, h: boxH - 0.1, align: 'center', valign: 'middle' }
    );
    // Arrow
    slide.addShape(pptx.ShapeType.rightArrow, {
      x: startX + boxW + 0.1,
      y: flowY + 0.17,
      w: 0.6,
      h: 0.2,
      fill: { color: COLOURS.accent },
      line: { color: COLOURS.accent },
    });
    // Proposed box
    const propX = startX + boxW + 0.8;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: propX,
      y: flowY,
      w: boxW,
      h: boxH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.1,
    });
    slide.addText(
      [
        { text: 'Proposed', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } },
        { text: '\nAligned Adoption & Revenue', options: { fontSize: FONT_SIZE.DETAIL, color: COLOURS.primary } },
      ],
      { x: propX + 0.05, y: flowY + 0.05, w: boxW - 0.1, h: boxH - 0.1, align: 'center', valign: 'middle' }
    );
    // Bullets on the left under the flow diagram using proper bullet indentation
    const bulletX = 0.5;
    const bulletY = flowY + boxH + 0.25;
    const bulletW = 4.5;
    slide.addText(
      [
        { text: 'Adoption is racing; revenue is not', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } },
        { text: 'Proposed change: tie pricing to value delivered', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } },
        { text: 'Ask: approve a pricing option aligned to our objectives', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } },
      ],
      { x: bulletX, y: bulletY, w: bulletW, h: 1.2, wrap: true, paraSpaceAfter: FONT_SIZE.TEXT * 0.3 }
    );
    // Bar chart to illustrate adoption vs bookings vs peers
    const chartData = [
      { name: 'Adoption', labels: ['Scale'], values: [10] },
      { name: 'Our Bookings', labels: ['Scale'], values: [1.5] },
      { name: 'Peers Norm', labels: ['Scale'], values: [6] },
    ];
    slide.addChart(pptx.ChartType.bar, chartData, {
      x: 5.3,
      y: 2.0,
      w: 4.5,
      h: 2.0,
      barDir: 'col',
      showLegend: true,
      catAxisLabelFontSize: 8,
      valAxisLabelFontSize: 8,
      catAxisLineColor: COLOURS.primary,
      valAxisLineColor: COLOURS.primary,
      catAxisLabelColor: COLOURS.primary,
      valAxisLabelColor: COLOURS.primary,
      valAxisMajorGridLine: { style: 'none' },
      valAxisMinVal: 0,
      valAxisMaxVal: 10,
      valAxisMajorUnit: 2,
      chartColors: [COLOURS.chartBar1, COLOURS.chartBar2, COLOURS.chartBar3],
      showTitle: true,
      title: 'Relative Scale (x10 baseline)',
      titleColor: COLOURS.primary,
      titleFontSize: 10,
      legendPos: 'b',
    });
    // Footnotes
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 3: Current Strategy & Today’s Results
   * This slide contrasts the existing pricing model with the resulting business
   * outcomes. Two panels summarise the current model and its consequences. A
   * bar chart at the bottom highlights the gap between adoption and monetisation.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [{ text: "Current Strategy & Today's Results", options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Left panel (Model today)
    const panelY = 1.1;
    const panelH = 1.8;
    const panelW = 4.5;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.5,
      y: panelY,
      w: panelW,
      h: panelH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    slide.addText(
      [
        { text: 'Model — today\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } },
        { text: 'Cloud = free (bundled with Oracle/partner clouds)', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'On‑prem / RDS = tiered per DB', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'Monetisation = audit overage only', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'Sales/console gaps & setup friction', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
      ],
      { x: 0.55, y: panelY + 0.1, w: panelW - 0.1, h: panelH - 0.1, wrap: true, paraSpaceAfter: FONT_SIZE.TEXT * 0.3 }
    );
    // Right panel (Results)
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 5.0,
      y: panelY,
      w: panelW,
      h: panelH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    slide.addText(
      [
        { text: 'Results — what happens\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } },
        { text: 'Adoption grows fast', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'Revenue grows slowly', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'We capture <20% of market‑expected revenue for this adoption', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
      ],
      { x: 5.05, y: panelY + 0.1, w: panelW - 0.1, h: panelH - 0.1, wrap: true, paraSpaceAfter: FONT_SIZE.TEXT * 0.3 }
    );
    // Bar chart comparing adoption vs revenue vs peers
    const chartData2 = [
      { name: 'Adoption (10×)', labels: ['Relative'], values: [10] },
      { name: 'Oracle Revenue (<2×)', labels: ['Relative'], values: [1.7] },
      { name: 'Peers Revenue (3–10×)', labels: ['Relative'], values: [6] },
    ];
    slide.addChart(pptx.ChartType.bar, chartData2, {
      x: 2.2,
      y: 3.2,
      w: 5.6,
      h: 1.6,
      barDir: 'col',
      showLegend: true,
      legendPos: 'b',
      valAxisMinVal: 0,
      valAxisMaxVal: 10,
      valAxisMajorUnit: 2,
      showTitle: true,
      title: 'Adoption vs Revenue vs Peers',
      titleColor: COLOURS.primary,
      titleFontSize: 9,
      chartColors: [COLOURS.chartBar1, COLOURS.chartBar2, COLOURS.chartBar3],
      catAxisLabelColor: COLOURS.primary,
      valAxisLabelColor: COLOURS.primary,
      catAxisLineColor: COLOURS.primary,
      valAxisLineColor: COLOURS.primary,
      valAxisMajorGridLine: { style: 'none' },
    });
    addFootnotes(slide, ['ociAllow', 'market']);
  }

  /**
   * Slide 4: Customer Outcomes We Price To
   * Demonstrates the value we deliver to customers through three concrete outcomes:
   * reducing breach risk, passing audits faster and speeding time‑to‑baseline.
   * Each outcome is encapsulated in its own tile with a matching icon.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [{ text: 'Customer Outcomes We Price To', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Define positions for three tiles
    const tileY = 1.3;
    const tileH = 2.2;
    const tileW = 3.0;
    const tileXPositions = [0.5, 3.75, 7.0 - 0.5];
    // Content for each outcome
    const outcomes = [
      {
        title: 'Reduce Breach Risk',
        body: 'Policies, SQL Firewall management and runbooks keep sensitive data safe.',
        icon: icons.shield,
      },
      {
        title: 'Pass Audits Faster',
        body: 'Baselines, drift alerts and retention policies accelerate audit readiness.',
        icon: icons.file,
      },
      {
        title: 'Speed Baseline',
        body: 'Automated profiling and AI recommendations shorten onboarding time.',
        icon: icons.clock,
      },
    ];
    outcomes.forEach((oc, idx) => {
      const x = 0.5 + idx * 3.15;
      // Tile background
      slide.addShape(pptx.ShapeType.roundRect, {
        x: x,
        y: tileY,
        w: tileW,
        h: tileH,
        fill: { color: COLOURS.panelBg },
        line: { color: COLOURS.accent },
        rectRadius: 0.08,
      });
      // Icon circle
      slide.addShape(pptx.ShapeType.ellipse, {
        x: x + 0.1,
        y: tileY + 0.15,
        w: 0.5,
        h: 0.5,
        fill: { color: COLOURS.accent },
        line: { color: COLOURS.accent },
      });
      // Icon image inside circle
      slide.addImage({ data: oc.icon, x: x + 0.12, y: tileY + 0.17, w: 0.46, h: 0.46 });
      // Title
      slide.addText(
        [{ text: oc.title, options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }],
        { x: x + 0.7, y: tileY + 0.15, w: tileW - 0.8, h: 0.4, wrap: true }
      );
      // Body
      slide.addText(
        [{ text: oc.body, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }],
        { x: x + 0.1, y: tileY + 0.7, w: tileW - 0.2, h: 1.4, wrap: true }
      );
    });
    addFootnotes(slide, ['ociCompute']);
  }

  /**
   * Slide 5: Market Size & Current Capture
   * Presents the total addressable market, regional share and our current capture
   * using a combination of text and a funnel diagram. The funnel conveys how
   * overall DB usage narrows down to our paying customers.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [{ text: 'Market Size & Current Capture', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Text summary of TAM and share using proper bullets
    slide.addText(
      [
        { text: 'TAM (Enterprise DB Security) grows from $15.9B (2024) to $68.3B (2034) at 15.7% CAGR', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'North America holds 41.5% share (~$6.5B revenue in 2024)', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'US DB security market worth $6.2B (2024) with 13.8% CAGR', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
        { text: 'Our capture today: <20% of expected revenue', options: { bullet: { indent: BULLET_INDENT }, fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } },
      ],
      { x: 0.5, y: 1.1, w: 5.5, h: 1.6, wrap: true, paraSpaceAfter: FONT_SIZE.TEXT * 0.3 }
    );
    // Funnel diagram: four tiers
    const funnelX = 6.2;
    const funnelY = 1.1;
    const tierHeights = [0.6, 0.6, 0.6, 0.6];
    const tierWidths = [3.0, 2.3, 1.6, 0.9];
    const tierLabels = ['All DBs', 'Oracle DBs', 'Data Safe active', 'Paying'];
    tierHeights.forEach((h, i) => {
      const y = funnelY + tierHeights.slice(0, i).reduce((a, b) => a + b, 0) + i * 0.05;
      const w = tierWidths[i];
      const x = funnelX + (3.0 - w) / 2;
      // Panel rectangle
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: y,
        w: w,
        h: h,
        fill: { color: COLOURS.panelBg },
        line: { color: COLOURS.accent },
      });
      // Label inside
      slide.addText(
        [{ text: tierLabels[i], options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } }],
        { x: x, y: y + 0.15, w: w, h: 0.3, align: 'center', valign: 'middle' }
      );
    });
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 6: Best‑Adopted OCI Service — is it free or charged?
   * Summarises the most successful OCI offering (Always Free) and illustrates
   * how it uses free allowances to drive adoption while providing a clear
   * upsell path. This slide inspires our pricing approach.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [{ text: 'Best‑Adopted OCI Service', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }, { text: ' — Free or Charged?', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.accent, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Information tile
    const tileX = 0.5;
    const tileY = 1.1;
    const tileW = 9;
    const tileH = 2.5;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: tileX,
      y: tileY,
      w: tileW,
      h: tileH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    // Four rows: Service, Why it wins, Monetisation path, Lesson
    const rowHeight = tileH / 4;
    const headers = ['Service', 'Why it wins', 'Monetisation', 'Lesson for Data Safe'];
    const values = [
      'OCI Always Free (Compute & Storage)',
      'Easy entry: up to 4 OCPUs & 24 GB RAM free plus 10 TB/month outbound data',
      'Upsell path: pay as you scale compute, storage or exceed 10 TB outbound',
      'Provide free baseline usage with clear prompts for heavy jobs',
    ];
    headers.forEach((hdr, idx) => {
      const yPos = tileY + idx * rowHeight;
      // Header cell
      slide.addShape(pptx.ShapeType.rect, {
        x: tileX + 0.05,
        y: yPos,
        w: 2.5,
        h: rowHeight,
        fill: { color: COLOURS.lightBg },
        line: { color: COLOURS.accent },
      });
      slide.addText(
        [{ text: hdr, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.accent, bold: true } }],
        { x: tileX + 0.05, y: yPos + 0.07, w: 2.5, h: rowHeight - 0.14, align: 'left', valign: 'middle', margin: 0.05 }
      );
      // Value cell
      slide.addShape(pptx.ShapeType.rect, {
        x: tileX + 2.6,
        y: yPos,
        w: tileW - 2.65,
        h: rowHeight,
        fill: { color: COLOURS.lightBg },
        line: { color: COLOURS.accent },
      });
      slide.addText(
        [{ text: values[idx], options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }],
        { x: tileX + 2.65, y: yPos + 0.07, w: tileW - 2.75, h: rowHeight - 0.14, wrap: true }
      );
    });
    addFootnotes(slide, ['ociCompute', 'ociAllow']);
  }

  /**
   * Slide 7: The Big 3 CSPs and Their Strategy
   * Highlights how AWS, Azure and GCP monetise their security services. The
   * comparison underscores the competitive context and provides anchors for our
   * own pricing considerations.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [{ text: 'The Big 3 CSPs and Their Strategy', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Define columns: name, model, note
    const colXs = [0.5, 3.8, 7.1];
    const colWidth = 2.7;
    const providers = [
      {
        title: 'AWS',
        model: 'Usage‑based security services',
        note: 'GuardDuty: $1/GB up to 500 GB, then cheaper tiers; CloudTrail analysis per million events',
        colour: COLOURS.chartBar1,
      },
      {
        title: 'Azure',
        model: 'Per‑resource pricing (per DB/VM)',
        note: 'Defender for SQL: $15 per instance/mo (Azure) or $10.95 per vCore/mo; first month free',
        colour: COLOURS.chartBar2,
      },
      {
        title: 'GCP',
        model: 'Usage‑based with subscription units',
        note: 'DLP: $1/GB up to 50 TB; $0.75/GB over 50 TB; Content inspection & transformation priced separately',
        colour: COLOURS.chartBar3,
      },
    ];
    providers.forEach((prov, idx) => {
      const x = colXs[idx];
      // Card background
      slide.addShape(pptx.ShapeType.roundRect, {
        x: x,
        y: 1.1,
        w: colWidth,
        h: 2.4,
        fill: { color: COLOURS.panelBg },
        line: { color: prov.colour },
        rectRadius: 0.08,
      });
      // Provider title
      slide.addText(
        [{ text: prov.title, options: { fontSize: FONT_SIZE.SECTION_TITLE, color: prov.colour, bold: true } }],
        { x: x + 0.1, y: 1.15, w: colWidth - 0.2, h: 0.3 }
      );
      // Model line
      slide.addText(
        [{ text: prov.model, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } }],
        { x: x + 0.1, y: 1.45, w: colWidth - 0.2, h: 0.4, wrap: true }
      );
      // Note
      slide.addText(
        [{ text: prov.note, options: { fontSize: FONT_SIZE.DETAIL, color: COLOURS.primary } }],
        { x: x + 0.1, y: 1.8, w: colWidth - 0.2, h: 1.6, wrap: true }
      );
    });
    addFootnotes(slide, ['aws', 'azure', 'gcp']);
  }

  /**
   * Slide 8: How Do We Compare with CSPs
   * Provides a candid comparison of Oracle Data Safe against AWS, Azure and GCP
   * across four dimensions: capabilities, scope, awareness and user experience.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [{ text: 'How Do We Compare with CSPs?', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Table data: first row is header
    const rows = [
      [ { text: '', options: { fill: { color: COLOURS.panelBg }, color: COLOURS.primary, bold: true } }, { text: 'Oracle', options: { fill: { color: COLOURS.panelBg }, color: COLOURS.primary, bold: true } }, { text: 'AWS', options: { fill: { color: COLOURS.panelBg }, color: COLOURS.primary, bold: true } }, { text: 'Azure', options: { fill: { color: COLOURS.panelBg }, color: COLOURS.primary, bold: true } }, { text: 'GCP', options: { fill: { color: COLOURS.panelBg }, color: COLOURS.primary, bold: true } } ],
      [ { text: 'Capabilities', options: { bold: true } }, { text: 'Deep DB‑native features (SQL Firewall, ExaCC bulk ops, AI Advisor)', options: {} }, { text: 'General scanning & masking', options: {} }, { text: 'Resource‑level security', options: {} }, { text: 'DLP scanning & classification', options: {} } ],
      [ { text: 'Scope', options: { bold: true } }, { text: 'DB‑centric', options: {} }, { text: 'Multi‑asset', options: {} }, { text: 'Multi‑asset', options: {} }, { text: 'Multi‑asset', options: {} } ],
      [ { text: 'Awareness', options: { bold: true } }, { text: 'Limited incentives & console visibility', options: {} }, { text: 'Strong marketplace & marketing', options: {} }, { text: 'Integrated in Security Center', options: {} }, { text: 'Integrated in Cloud Security', options: {} } ],
      [ { text: 'User Experience', options: { bold: true } }, { text: 'Improving: auto‑registration & one‑click upgrade', options: {} }, { text: 'Straightforward onboarding', options: {} }, { text: 'Predictable pricing by asset count', options: {} }, { text: 'Complex pricing & configuration', options: {} } ],
    ];
    // Table styling
    const tblOpts = {
      x: 0.5,
      y: 1.1,
      w: 9,
      h: 2.4,
      colW: [1.6, 1.9, 1.9, 1.9, 1.9],
      rowH: [0.4, 0.5, 0.5, 0.5, 0.5],
      border: { pt: 0.5, color: COLOURS.accent },
      fill: { color: COLOURS.lightBg },
      valign: 'middle',
      align: 'left',
      color: COLOURS.primary,
      fontSize: FONT_SIZE.DETAIL,
    };
    slide.addTable(rows, tblOpts);
    addFootnotes(slide, ['aws', 'azure', 'gcp']);
  }

  /**
   * Slide 9: Business Objectives for Data Safe
   * Sets out the four high‑level business objectives that our pricing must
   * support, each paired with a metric. A 2×2 grid helps the audience quickly
   * scan and remember the goals.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [{ text: 'Business Objectives for Data Safe', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    const objX = [0.5, 5.0];
    const objY = [1.2, 3.0];
    const objW = 4.3;
    const objH = 1.6;
    const objectives = [
      {
        title: 'Monetise Heavy Jobs',
        body: 'Price discovery, masking & retention without slowing cloud adoption.',
        metric: 'Attach Rate',
      },
      {
        title: 'Defend Oracle DB Franchise',
        body: 'Protect ExaCS/CC and drive DB renewal & expansion.',
        metric: 'NRR',
      },
      {
        title: 'Finish Audits Faster',
        body: 'Help customers cut manual work and meet compliance quicker.',
        metric: 'Time‑to‑Baseline',
      },
      {
        title: 'Maintain Healthy Margins',
        body: 'Keep GM% strong with simple, repeatable SKUs.',
        metric: 'GM%',
      },
    ];
    objectives.forEach((obj, i) => {
      const x = objX[i % 2];
      const y = objY[Math.floor(i / 2)];
      // Card background
      slide.addShape(pptx.ShapeType.roundRect, {
        x: x,
        y: y,
        w: objW,
        h: objH,
        fill: { color: COLOURS.panelBg },
        line: { color: COLOURS.accent },
        rectRadius: 0.08,
      });
      // Title
      slide.addText(
        [{ text: obj.title, options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }],
        { x: x + 0.1, y: y + 0.1, w: objW - 0.2, h: 0.4, wrap: true }
      );
      // Body
      slide.addText(
        [{ text: obj.body, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }],
        { x: x + 0.1, y: y + 0.5, w: objW - 0.2, h: 0.7, wrap: true }
      );
      // Metric
      slide.addText(
        [
          { text: obj.metric, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.accent, bold: true } },
        ],
        { x: x + 0.1, y: y + 1.2, w: objW - 0.2, h: 0.3 }
      );
    });
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 10: Option 1 – Cloud Free, Monetise On‑Prem Heavily
   * Introduces the first pricing option as a structured card: what it is, what
   * it optimises for, its pros/cons and expected KPI outlook.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Option 1: Cloud Free', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }, { text: ' — Monetise On‑Prem Heavily', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.accent, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    const cardX = 0.5;
    const cardY = 1.1;
    const cardW = 9;
    const cardH = 3.1;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: cardX,
      y: cardY,
      w: cardW,
      h: cardH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    // What it is
    slide.addText(
      [ { text: 'What it is:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Keep cloud free; charge more off‑cloud.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 0.1, w: cardW - 0.2, h: 0.6, wrap: true }
    );
    // Optimised for
    slide.addText(
      [ { text: 'Optimised for:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'High adoption (OCI), medium bookings, medium profitability.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 0.7, w: cardW - 0.2, h: 0.5, wrap: true }
    );
    // Pros & Cons
    slide.addText(
      [ { text: 'Pros:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Free cloud fuels adoption; monetises on‑prem strongly.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }, { text: '\n\nCons:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Monetisation gap persists; off‑cloud pushback; incentives misaligned.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 1.2, w: 4.7, h: 1.4, wrap: true }
    );
    // KPI outlook
    slide.addText(
      [ { text: 'KPI outlook:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Bookings: Medium\nProfitability: Medium\nAdoption: High', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 5.0, y: cardY + 1.2, w: 3.5, h: 1.4, wrap: true }
    );
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 11: Option 1 — Scenario Analysis
   * Evaluates Option 1 under three scenarios (Low, Medium, High). Each column
   * explains possible outcomes, leading indicators and risks.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Option 1 — Scenario Analysis', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    const colW = 2.9;
    const colX = [0.5, 3.7, 6.9];
    const scenarios = [
      {
        header: 'Low',
        points: ['Cloud grows; revenue flat', 'On‑prem pushback'],
        indicators: '% paying off‑cloud ↓, ExaCC footprint small',
        risks: 'Monetisation gap persists; misaligned incentives',
        colour: COLOURS.warning,
      },
      {
        header: 'Medium',
        points: ['Steady on‑prem', 'Cloud still non‑monetised'],
        indicators: 'Off‑cloud attach stable; adoption steady',
        risks: 'Incentives still misaligned',
        colour: COLOURS.accent,
      },
      {
        header: 'High',
        points: ['Big ExaCC/FSI wins', 'Poor linkage to broad adoption'],
        indicators: '% paying off‑cloud ↑, ExaCC deals',
        risks: 'Overall revenue still trails adoption',
        colour: COLOURS.success,
      },
    ];
    scenarios.forEach((sc, idx) => {
      const x = colX[idx];
      // Header bar
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: 1.0,
        w: colW,
        h: 0.3,
        fill: { color: sc.colour },
        line: { color: sc.colour },
      });
      slide.addText(
        [{ text: sc.header, options: { fontSize: FONT_SIZE.SECTION_TITLE, color: 'FFFFFF', bold: true } }],
        { x: x, y: 1.0, w: colW, h: 0.3, align: 'center', valign: 'middle' }
      );
      // Body box
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: 1.3,
        w: colW,
        h: 2.5,
        fill: { color: COLOURS.panelBg },
        line: { color: sc.colour },
      });
      // Points
      const bodyRuns = [];
      sc.points.forEach((p) => {
        bodyRuns.push({ text: '\u2022 ' + p + '\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      });
      bodyRuns.push({ text: '\nLeading Indicators: ', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } });
      bodyRuns.push({ text: sc.indicators + '\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      bodyRuns.push({ text: 'Risks: ', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } });
      bodyRuns.push({ text: sc.risks, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      slide.addText(
        bodyRuns,
        { x: x + 0.05, y: 1.35, w: colW - 0.1, h: 2.45, wrap: true }
      );
    });
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 12: Option 2 – Full Consumption‑Based Model
   * Describes a fully metered model where revenue follows usage. Outlines
   * benefits and downsides along with the KPI outlook.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Option 2: Full Consumption‑Based', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }, { text: ' — Meter Everything', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.accent, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    const cardX = 0.5;
    const cardY = 1.1;
    const cardW = 9;
    const cardH = 3.1;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: cardX,
      y: cardY,
      w: cardW,
      h: cardH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    // Description
    slide.addText(
      [ { text: 'What it is:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Meter scans, masking & storage everywhere. Revenue tracks usage; parity with AWS/GCP.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 0.1, w: cardW - 0.2, h: 0.6, wrap: true }
    );
    slide.addText(
      [ { text: 'Optimised for:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Bookings high; profitability medium‑low (COGS sensitive); adoption medium.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 0.7, w: cardW - 0.2, h: 0.5, wrap: true }
    );
    slide.addText(
      [ { text: 'Pros:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Direct link adoption→ARR; clean unit economics.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }, { text: '\n\nCons:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Adoption friction in OCI; bill predictability concerns; margin swings if costs rise.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 1.2, w: 5.2, h: 1.4, wrap: true }
    );
    slide.addText(
      [ { text: 'KPI outlook:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Bookings: High\nProfitability: Medium‑Low\nAdoption: Medium', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 5.5, y: cardY + 1.2, w: 3.4, h: 1.4, wrap: true }
    );
    addFootnotes(slide, ['gcp']);
  }

  /**
   * Slide 13: Option 2 — Scenario Analysis
   * Explores Option 2 outcomes under low, medium and high scenarios. Each
   * column summarises the outcome, indicators and risks.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Option 2 — Scenario Analysis', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    const colW = 2.9;
    const colX = [0.5, 3.7, 6.9];
    const scenarios2 = [
      {
        header: 'Low',
        points: ['Buyers resist paywalls', 'Slower adoption', 'Small ARR lift'],
        indicators: 'GB scanned/masked ↓; retention tiers low',
        risks: 'Surprise bills; churn if usage spikes',
        colour: COLOURS.warning,
      },
      {
        header: 'Medium',
        points: ['Healthy linkage usage→ARR', 'Margins depend on storage/compute COGS'],
        indicators: 'Usage stable; cost of goods fluctuates',
        risks: 'Profitability sensitive to storage/compute costs',
        colour: COLOURS.accent,
      },
      {
        header: 'High',
        points: ['Heavy scans/masking', 'ARR strong'],
        indicators: 'GB scanned/masked ↑; overage frequency high',
        risks: 'Discount pressure on usage rates',
        colour: COLOURS.success,
      },
    ];
    scenarios2.forEach((sc, idx) => {
      const x = colX[idx];
      // Header
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: 1.0,
        w: colW,
        h: 0.3,
        fill: { color: sc.colour },
        line: { color: sc.colour },
      });
      slide.addText(
        [{ text: sc.header, options: { fontSize: FONT_SIZE.SECTION_TITLE, color: 'FFFFFF', bold: true } }],
        { x: x, y: 1.0, w: colW, h: 0.3, align: 'center', valign: 'middle' }
      );
      // Body
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: 1.3,
        w: colW,
        h: 2.5,
        fill: { color: COLOURS.panelBg },
        line: { color: sc.colour },
      });
      const bodyRuns = [];
      sc.points.forEach((p) => {
        bodyRuns.push({ text: '\u2022 ' + p + '\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      });
      bodyRuns.push({ text: '\nLeading Indicators: ', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } });
      bodyRuns.push({ text: sc.indicators + '\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      bodyRuns.push({ text: 'Risks: ', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } });
      bodyRuns.push({ text: sc.risks, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      slide.addText(
        bodyRuns,
        { x: x + 0.05, y: 1.35, w: colW - 0.1, h: 2.45, wrap: true }
      );
    });
    addFootnotes(slide, ['gcp']);
  }

  /**
   * Slide 14: Option 3 – Hybrid (Platform + Usage, G/B/B)
   * Introduces the hybrid option which combines per‑DB platform pricing with
   * metered charges for heavy jobs. Clearly explains what it is, what it
   * optimises for, pros/cons and KPI outlook.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Option 3: Hybrid', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } }, { text: ' — Platform + Usage', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.accent, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    const cardX = 0.5;
    const cardY = 1.1;
    const cardW = 9;
    const cardH = 3.1;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: cardX,
      y: cardY,
      w: cardW,
      h: cardH,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    slide.addText(
      [ { text: 'What it is:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Per‑managed‑DB platform pricing for governance; usage only for heavy jobs; clear fences.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 0.1, w: cardW - 0.2, h: 0.6, wrap: true }
    );
    slide.addText(
      [ { text: 'Optimised for:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'High adoption + scalable monetisation + margin control.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 0.7, w: cardW - 0.2, h: 0.5, wrap: true }
    );
    slide.addText(
      [ { text: 'Pros:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Easy entry (Essential); pay for value; protect margins; clear upsell.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }, { text: '\n\nCons:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Requires accurate metering & simple UX; sales training needed.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 0.1, y: cardY + 1.2, w: 5.2, h: 1.4, wrap: true }
    );
    slide.addText(
      [ { text: 'KPI outlook:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Bookings: Medium‑High\nProfitability: Medium‑High\nAdoption: High', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: cardX + 5.5, y: cardY + 1.2, w: 3.4, h: 1.4, wrap: true }
    );
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 15: Option 3 — Scenario Analysis
   * Considers Option 3 performance under low, medium and high adoption scenarios.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Option 3 — Scenario Analysis', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    const colW = 2.9;
    const colX = [0.5, 3.7, 6.9];
    const scenarios3 = [
      {
        header: 'Low',
        points: ['Adoption steady; bookings modest but better than Option 1'],
        indicators: 'Managed DB count stable; limited Advanced/Enterprise uptake',
        risks: 'Metering accuracy; paywall fatigue; enablement gaps',
        colour: COLOURS.warning,
      },
      {
        header: 'Medium',
        points: ['Good uptake in cloud and off‑cloud', 'ARR scales via DB count + usage'],
        indicators: 'Advanced/Enterprise mix grows; GB scanned/masked steady',
        risks: 'Enablement; balancing free vs paid features',
        colour: COLOURS.accent,
      },
      {
        header: 'High',
        points: ['Enterprise tier + heavy jobs usage', 'Strong ARR; healthy GM'],
        indicators: 'Managed DB count ↑; GB scanned/masked ↑; retention ↑',
        risks: 'Paywalls; training; complexity of bundles',
        colour: COLOURS.success,
      },
    ];
    scenarios3.forEach((sc, idx) => {
      const x = colX[idx];
      // Header
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: 1.0,
        w: colW,
        h: 0.3,
        fill: { color: sc.colour },
        line: { color: sc.colour },
      });
      slide.addText(
        [{ text: sc.header, options: { fontSize: FONT_SIZE.SECTION_TITLE, color: 'FFFFFF', bold: true } }],
        { x: x, y: 1.0, w: colW, h: 0.3, align: 'center', valign: 'middle' }
      );
      // Body
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: 1.3,
        w: colW,
        h: 2.5,
        fill: { color: COLOURS.panelBg },
        line: { color: sc.colour },
      });
      const bodyRuns = [];
      sc.points.forEach((p) => {
        bodyRuns.push({ text: '\u2022 ' + p + '\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      });
      bodyRuns.push({ text: '\nLeading Indicators: ', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } });
      bodyRuns.push({ text: sc.indicators + '\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      bodyRuns.push({ text: 'Risks: ', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, bold: true } });
      bodyRuns.push({ text: sc.risks, options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } });
      slide.addText(
        bodyRuns,
        { x: x + 0.05, y: 1.35, w: colW - 0.1, h: 2.45, wrap: true }
      );
    });
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 16: Recommendation & Rationale
   * Presents the recommended option (Option 3) and explains why it wins. A
   * checklist summarises advantages, and a brief note explains what changes
   * with the recommendation. A small table contrasts Options 1 and 2 to the
   * recommendation across key objectives.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Recommendation & Rationale', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Left side: recommended option summary
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.5,
      y: 1.0,
      w: 4.5,
      h: 3.0,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    slide.addText(
      [ { text: 'We recommend: Option 3 (Hybrid)', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: '\n\nWhy it wins:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: '• Balances adoption, bookings & profitability\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }, { text: '• Matches how buyers pay elsewhere\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }, { text: '• Retains DB‑native edge & clear value story\n', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } }, { text: '• Defensible and simple to explain', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: 0.6, y: 1.1, w: 4.3, h: 2.0, wrap: true }
    );
    // Right side: what changes + comparison check
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 5.1,
      y: 1.0,
      w: 4.4,
      h: 3.0,
      fill: { color: COLOURS.panelBg },
      line: { color: COLOURS.accent },
      rectRadius: 0.08,
    });
    slide.addText(
      [ { text: 'What changes:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Good/Better/Best packages\nMeters for heavy jobs\nIn‑console prompts & guardrails', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: 5.2, y: 1.1, w: 4.2, h: 1.2, wrap: true }
    );
    // Mini comparison table: Objectives vs Options
    const compRows = [
      [ { text: '', options: { bold: true } }, { text: 'Option 1', options: { bold: true } }, { text: 'Option 2', options: { bold: true } }, { text: 'Option 3', options: { bold: true } } ],
      [ { text: 'Adoption', options: { bold: true } }, { text: '✓', options: { color: COLOURS.success } }, { text: '○', options: { color: COLOURS.warning } }, { text: '✓', options: { color: COLOURS.success } } ],
      [ { text: 'Bookings', options: { bold: true } }, { text: '○', options: { color: COLOURS.warning } }, { text: '✓', options: { color: COLOURS.success } }, { text: '✓', options: { color: COLOURS.success } } ],
      [ { text: 'Profitability', options: { bold: true } }, { text: '○', options: { color: COLOURS.warning } }, { text: '○', options: { color: COLOURS.warning } }, { text: '✓', options: { color: COLOURS.success } } ],
      [ { text: 'Simplicity', options: { bold: true } }, { text: '✓', options: { color: COLOURS.success } }, { text: '○', options: { color: COLOURS.warning } }, { text: '✓', options: { color: COLOURS.success } } ],
    ];
    slide.addTable(compRows, {
      x: 5.2,
      y: 2.4,
      w: 4.2,
      h: 1.6,
      colW: [1.7, 0.8, 0.8, 0.8],
      rowH: [0.35, 0.35, 0.35, 0.35, 0.35],
      border: { pt: 0.5, color: COLOURS.accent },
      color: COLOURS.primary,
      fontSize: FONT_SIZE.DETAIL,
      valign: 'middle',
      align: 'center',
    });
    addFootnotes(slide, ['market']);
  }

  /**
   * Slide 17: Decision & Next Steps
   * Concludes the deck with a clear ask and a 90‑day timeline broken into
   * three phases. A simple horizontal timeline helps executives understand
   * what happens when if they approve the recommendation. The slide ends
   * with a thank‑you note.
   */
  {
    const slide = pptx.addSlide();
    slide.background = { color: COLOURS.lightBg };
    slide.addText(
      [ { text: 'Decision & Next Steps', options: { fontSize: FONT_SIZE.SLIDE_TITLE, color: COLOURS.primary, bold: true } } ],
      { x: 0.5, y: 0.3, w: 9, h: 0.6 }
    );
    // Ask summary
    slide.addText(
      [ { text: 'Ask:\n', options: { fontSize: FONT_SIZE.SECTION_TITLE, color: COLOURS.primary, bold: true } }, { text: 'Approve Option 3 along with fences, guardrails and the 90‑day plan.', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary } } ],
      { x: 0.5, y: 1.1, w: 9, h: 0.7, wrap: true }
    );
    // Timeline positions
    const tY = 2.0;
    const tH = 1.6;
    const tW = 9;
    const segments = [
      {
        title: 'T0–T30',
        desc: 'Metering & reporting; define SKUs; enable console paywalls',
        colour: COLOURS.accent,
      },
      {
        title: 'T31–T60',
        desc: 'Pilots (OCI + ExaCS/CC); sales & support enablement',
        colour: COLOURS.chartBar2,
      },
      {
        title: 'T61–T90',
        desc: 'GA release & migration communications',
        colour: COLOURS.chartBar3,
      },
    ];
    const segW = (tW - 0.6) / segments.length;
    segments.forEach((seg, idx) => {
      const x = 0.5 + idx * segW + idx * 0.3;
      // Box
      slide.addShape(pptx.ShapeType.roundRect, {
        x: x,
        y: tY,
        w: segW,
        h: tH,
        fill: { color: COLOURS.panelBg },
        line: { color: seg.colour },
        rectRadius: 0.05,
      });
      // Header bar
      slide.addShape(pptx.ShapeType.rect, {
        x: x,
        y: tY,
        w: segW,
        h: 0.35,
        fill: { color: seg.colour },
        line: { color: seg.colour },
      });
      slide.addText(
        [{ text: seg.title, options: { fontSize: FONT_SIZE.SECTION_TITLE, color: 'FFFFFF', bold: true } }],
        { x: x, y: tY, w: segW, h: 0.35, align: 'center', valign: 'middle' }
      );
      slide.addText(
        [{ text: seg.desc, options: { fontSize: FONT_SIZE.DETAIL, color: COLOURS.primary } }],
        { x: x + 0.05, y: tY + 0.4, w: segW - 0.1, h: 1.15, wrap: true }
      );
    });
    // Thank you note
    slide.addText(
      [ { text: 'Thanks, Sumanth', options: { fontSize: FONT_SIZE.TEXT, color: COLOURS.primary, italic: true } } ],
      { x: 0.5, y: 4.3, w: 9, h: 0.4 }
    );
    addFootnotes(slide, ['market']);
  }

  // Write the file
  await pptx.writeFile({ fileName: 'answer.pptx' });
}

buildPresentation().catch((err) => console.error(err));
