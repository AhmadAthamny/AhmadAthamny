// Build the RideGuard pitch deck (7-minute pitch, 5-part framework) with pptxgenjs.
//
//   npm install                      # pptxgenjs, react-icons, react, react-dom, sharp
//   python3 generate_images.py       # AI concept images -> assets/photos (cached)
//   node build_deck.js               # -> RideGuard_Pitch.pptx
//
// All text, numbers, tables and diagrams are drawn as native, editable PowerPoint
// elements; the AI images carry no text. The spoken script is in each slide's notes.
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const Fa = require("react-icons/fa6");

const ROOT = __dirname;
const PHOTOS = path.join(ROOT, "assets", "photos");
const OUT = path.join(ROOT, "RideGuard_Pitch.pptx");
const APPLY_THEME = path.join(__dirname, "apply_theme.js"); // from the pptx skill

// ------------------------------------------------------------------ theme --
// Mid-tone "tech" look: slate statement slides, soft cool-grey content slides,
// amber = radar warning signal, teal = safe / tech.
const HEX = {
  ink: "1B2836", light: "F4F6F8", slate: "34475A", bg: "E3E8ED",
  amber: "F2A33A", teal: "177E72", red: "C0433E", tealLt: "8FD3C7",
  muted: "4A5868", mist: "C3CFDA",
};
const THEME = {
  name: "RideGuard",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: HEX.ink, lt1: HEX.light, dk2: HEX.slate, lt2: HEX.bg,
    accent1: HEX.amber, accent2: HEX.teal, accent3: HEX.red, accent4: HEX.tealLt,
    accent5: HEX.muted, accent6: HEX.mist, hlink: HEX.teal, folHlink: HEX.muted,
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
pres.title = "RideGuard Pitch";
pres.author = "Ahmad";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const INK = C.text1, SLATE = C.text2, LIGHT = C.background1, BG = C.background2;
const AMBER = C.accent1, TEAL = C.accent2, RED = C.accent3, TEAL_LT = C.accent4;
const MUTED = C.accent5, MIST = C.accent6;
const W = 13.333;

// ---------------------------------------------------------------- helpers --
async function icon(Comp, hex, px = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(Comp, { color: "#" + hex, size: px }));
  const buf = await sharp(Buffer.from(svg)).resize(px, px).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

async function gradient(name, w, h, horizontal, stops) {
  // A translucent slate gradient PNG used to darken part of a photo behind text.
  const [x2, y2] = horizontal ? ["100%", "0%"] : ["0%", "100%"];
  const s = stops.map(([o, a]) =>
    `<stop offset="${o}" stop-color="#${HEX.slate}" stop-opacity="${a}"/>`).join("");
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}">
    <defs><linearGradient id="g" x1="0%" y1="0%" x2="${x2}" y2="${y2}">${s}</linearGradient></defs>
    <rect width="100%" height="100%" fill="url(#g)"/></svg>`;
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

const photo = (n) => path.join(PHOTOS, n + ".png");
const shadow = () => ({ type: "outer", color: "1B2836", opacity: 0.12, blur: 8, offset: 2, angle: 90 });

function card(slide, x, y, w, h, fill, name, opts = {}) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h, rectRadius: 0.12, fill: { color: fill, transparency: opts.transparency || 0 },
    line: { type: "none" }, shadow: opts.shadow === false ? undefined : shadow(), objectName: name,
  });
}

function iconCircle(slide, x, y, d, fill, data, name) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" },
    objectName: name + " circle" });
  const p = d * 0.25;
  slide.addImage({ data, x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: "", objectName: name + " icon" });
}

function text(slide, t, o) {
  slide.addText(t, Object.assign({ isTextBox: true, margin: 0, valign: "top" }, o));
}

function heading(slide, eyebrow, title) {
  slide.addText(eyebrow, { placeholder: "eyebrow" });
  slide.addText(title, { placeholder: "title" });
}

// ---------------------------------------------------------------- layouts --
function layout(title, dark, x, w, titleH = 0.9) {
  const fg = dark ? LIGHT : INK;
  pres.defineSlideMaster({
    title,
    background: { color: dark ? HEX.slate : HEX.bg },
    objects: [
      { placeholder: { options: { name: "eyebrow", type: "body", x, y: 0.42, w, h: 0.32, fontSize: 13,
        bold: true, charSpacing: 2, color: dark ? AMBER : TEAL, margin: 0, valign: "top", align: "left" }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x, y: 0.78, w, h: titleH, fontSize: 32,
        bold: true, color: fg, margin: 0, valign: "top", align: "left", fontFace: "Arial" }, text: "" } },
      { text: { text: "RideGuard  ·  Pitch 2026", options: { x: dark && x > 1 ? x : 0.6, y: 7.0, w: 4, h: 0.3,
        fontSize: 10, color: dark ? MIST : MUTED, margin: 0 } } },
    ],
    slideNumber: { x: 12.23, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: dark ? MIST : MUTED, align: "right", margin: 0 },
  });
}
layout("Content light", false, 0.6, 12.13);
layout("Content dark", true, 0.6, 12.13);
layout("Image left light", false, 6.2, 6.53, 1.3);
layout("Image right dark", true, 0.6, 5.7, 1.3);
pres.defineSlideMaster({ title: "Full bleed", background: { color: HEX.slate }, objects: [] });

// ----------------------------------------------------------------- slides --
async function build() {
  const I = {};
  const iconSpec = {
    warn: [Fa.FaTriangleExclamation, HEX.ink], sos: [Fa.FaTowerBroadcast, HEX.ink],
    chart: [Fa.FaChartLine, HEX.ink], rider: [Fa.FaPersonBiking, HEX.light],
    fleet: [Fa.FaTruckFast, HEX.light], city: [Fa.FaBuildingColumns, HEX.light],
    car: [Fa.FaCarSide, HEX.light], bike: [Fa.FaMotorcycle, HEX.ink],
    check: [Fa.FaCircleCheck, HEX.tealLt], cross: [Fa.FaCircleXmark, HEX.amber],
    warnAmber: [Fa.FaTriangleExclamation, HEX.amber], layers: [Fa.FaLayerGroup, HEX.light],
    anyBike: [Fa.FaBicycle, HEX.light], radar: [Fa.FaSatelliteDish, HEX.light],
    shield: [Fa.FaShieldHalved, HEX.light], chip: [Fa.FaMicrochip, HEX.light],
    bell: [Fa.FaBell, HEX.light], cloud: [Fa.FaCloud, HEX.light],
    flag: [Fa.FaFlagCheckered, HEX.light], bulb: [Fa.FaLightbulb, HEX.ink],
    chipMist: [Fa.FaMicrochip, HEX.mist],
  };
  for (const [k, [comp, hex]] of Object.entries(iconSpec)) I[k] = await icon(comp, hex);
  const fadeLeft = await gradient("left", 1600, 900, true, [["0%", 0.94], ["45%", 0.82], ["70%", 0.15], ["100%", 0]]);
  const fadeTop = await gradient("top", 1600, 900, false, [["0%", 0.94], ["50%", 0.75], ["72%", 0], ["100%", 0]]);

  // ===== 1. Title =========================================================
  pres.addSection({ title: "Opening" });
  let s = pres.addSlide({ masterName: "Full bleed", sectionTitle: "Opening" });
  s.addImage({ path: photo("title_rider"), x: 0, y: 0, w: W, h: 7.5, sizing: { type: "cover", w: W, h: 7.5 },
    altText: "A delivery rider on an e-bike at dusk, rear light glowing, cars behind", objectName: "Hero photo" });
  s.addImage({ data: fadeLeft, x: 0, y: 0, w: W, h: 7.5, altText: "", objectName: "Shade" });
  text(s, "STARTUP PITCH  ·  DECEMBER 2026", { x: 0.7, y: 2.0, w: 6, h: 0.35, fontSize: 14, bold: true,
    charSpacing: 3, color: AMBER, objectName: "Eyebrow" });
  text(s, "RideGuard", { x: 0.7, y: 2.45, w: 6.5, h: 1.15, fontSize: 66, bold: true, color: LIGHT,
    fontFace: "Arial", objectName: "Name" });
  text(s, "Smart safety for the riders who need it most", { x: 0.7, y: 3.75, w: 5.6, h: 1.0, fontSize: 26,
    color: LIGHT, objectName: "Tagline" });
  text(s, "A clip-on radar safety device and fleet dashboard for e-bikes and scooters",
    { x: 0.7, y: 4.95, w: 5.4, h: 0.65, fontSize: 16, color: MIST, objectName: "Subtitle" });
  text(s, "Presented by Ahmad", { x: 0.7, y: 6.45, w: 5, h: 0.35, fontSize: 14, color: MIST, objectName: "Presenter" });
  s.addNotes(
`[0:00–0:10 · Opening]
Hi, I'm Ahmad, and this is RideGuard: smart safety for the riders who need it most.`);

  // ===== 2. Challenge: the hook ===========================================
  pres.addSection({ title: "1. The Challenge" });
  s = pres.addSlide({ masterName: "Image left light", sectionTitle: "1. The Challenge" });
  s.addImage({ path: photo("street_scooters"), x: 0, y: 0, w: 5.8, h: 7.5, sizing: { type: "cover", w: 5.8, h: 7.5 },
    altText: "Delivery riders on scooters squeezing between a bus, a van and cars", objectName: "Street photo" });
  heading(s, "1 · THE CHALLENGE", "About 10 Israelis are hurt on e‑scooters every day");
  const stats = [
    ["3,912", RED, "scooter-riding casualties treated by Magen David Adom in 2025, about 10 a day"],
    ["16–24", INK, "age of the largest group: young men, the typical delivery rider"],
    ["8+ hrs", INK, "a day in traffic for delivery riders, with no safety technology at all"],
  ];
  stats.forEach(([n, col, label], i) => {
    const y = 2.35 + i * 1.3;
    if (i) s.addShape(pres.shapes.LINE, { x: 6.2, y: y - 0.15, w: 6.53, h: 0, line: { color: MIST, width: 1 }, objectName: `Rule ${i}` });
    text(s, n, { x: 6.2, y, w: 2.7, h: 0.95, fontSize: 46, bold: true, color: col, fontFace: "Arial",
      valign: "middle", objectName: `Stat ${i + 1} number` });
    text(s, label, { x: 9.0, y, w: 3.73, h: 0.95, fontSize: 16, color: MUTED, valign: "middle", objectName: `Stat ${i + 1} label` });
  });
  text(s, "Source: Magen David Adom data, reported by Ch10 (2025)", { x: 6.2, y: 6.45, w: 6.5, h: 0.3,
    fontSize: 10, color: MUTED, objectName: "Source" });
  s.addNotes(
`[0:10–0:45 · The Challenge]
Every day in Israel, about 10 people are hurt riding electric scooters.
Magen David Adom treated 3,912 scooter-riding casualties in 2025. The largest group was men aged 16 to 24, which is exactly the typical delivery rider.
These riders spend eight or more hours a day in traffic, with no safety technology at all.`);

  // ===== 3. Challenge: market + danger ====================================
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "1. The Challenge" });
  heading(s, "1 · THE CHALLENGE", "Delivery is booming while roads get deadlier");
  card(s, 0.6, 1.9, 7.4, 4.6, LIGHT, "Market card");
  text(s, "E-bike delivery market, global (US$ billions)", { x: 0.95, y: 2.15, w: 6.7, h: 0.4, fontSize: 18,
    bold: true, color: INK, objectName: "Chart title" });
  s.addChart(pres.charts.BAR, [{ name: "Market size", labels: ["2025", "2034"], values: [9.2, 24.8] }], {
    x: 0.85, y: 2.6, w: 4.4, h: 3.7, barDir: "col", barGapWidthPct: 70, chartColors: [HEX.teal],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '"$"0.0"B"', dataLabelFontSize: 16,
    dataLabelColor: HEX.ink, dataLabelFontBold: true, dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: HEX.muted, catAxisLabelFontSize: 14, catAxisLabelFontFace: "+mn-lt",
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    catAxisLineShow: false, valAxisMaxVal: 29, showLegend: false, objectName: "Market chart",
  });
  text(s, "2.7×", { x: 5.45, y: 3.0, w: 2.3, h: 1.0, fontSize: 54, bold: true, color: TEAL, fontFace: "Arial", objectName: "Growth number" });
  text(s, "growth expected by 2034 in e-bike delivery, our first market", { x: 5.45, y: 4.05, w: 2.3, h: 1.6,
    fontSize: 16, color: MUTED, objectName: "Growth label" });
  card(s, 8.3, 1.9, 4.43, 4.6, SLATE, "Danger card");
  s.addImage({ data: I.warnAmber, x: 8.7, y: 2.3, w: 0.55, h: 0.55, altText: "", objectName: "Warning icon" });
  text(s, "2025", { x: 8.7, y: 3.05, w: 3.6, h: 1.0, fontSize: 60, bold: true, color: AMBER, fontFace: "Arial", objectName: "Year" });
  text(s, "was the deadliest year on Israel’s roads in two decades", { x: 8.7, y: 4.15, w: 3.65, h: 1.5,
    fontSize: 22, color: LIGHT, objectName: "Danger text" });
  text(s, "Sources: Market Intelo, E-Bike Delivery Market report (one firm’s estimate); Times of Israel (2025)",
    { x: 0.6, y: 6.62, w: 12.1, h: 0.3, fontSize: 10, color: MUTED, objectName: "Sources" });
  s.addNotes(
`[0:45–1:10 · The Challenge]
And the problem is growing. One market report estimates e-bike delivery at 9.2 billion dollars in 2025, reaching 24.8 billion by 2034. That's almost three times bigger.
At the same time, 2025 was the deadliest year on Israel's roads in two decades.
(If asked: market estimates vary a lot between firms; this is one firm's estimate for the delivery segment.)`);

  // ===== 4. Challenge: the gap ============================================
  s = pres.addSlide({ masterName: "Content dark", sectionTitle: "1. The Challenge" });
  heading(s, "1 · THE CHALLENGE", "Cars got safety tech. E-bikes got nothing.");
  const features = ["Blind-spot warnings", "Automatic emergency calls", "Driver monitoring"];
  [["CARS", I.car, I.check, "Has "], ["E-BIKES & SCOOTERS", I.rider, I.cross, "No "]].forEach(([lab, ic, mark, pre], c) => {
    const x = 0.6 + c * 6.23;
    card(s, x, 1.95, 5.9, 3.55, LIGHT, `${lab} card`, { transparency: 90, shadow: false });
    iconCircle(s, x + 0.4, 2.25, 0.75, c ? AMBER : TEAL, ic, `${lab}`);
    text(s, lab, { x: x + 1.35, y: 2.25, w: 4.3, h: 0.75, fontSize: 22, bold: true, color: LIGHT,
      fontFace: "Arial", valign: "middle", objectName: `${lab} label` });
    features.forEach((f, i) => {
      const y = 3.35 + i * 0.6;
      s.addImage({ data: mark, x: x + 0.45, y: y + 0.05, w: 0.36, h: 0.36, altText: c ? "No" : "Yes", objectName: `${lab} mark ${i + 1}` });
      text(s, c ? `No ${f.charAt(0).toLowerCase()}${f.slice(1)}` : f, { x: x + 1.0, y, w: 4.6, h: 0.46,
        fontSize: 18, color: LIGHT, valign: "middle", objectName: `${lab} feature ${i + 1}` });
    });
  });
  text(s, [
    { text: "Delivery fleets carry the risk and the insurance costs, ", options: { color: LIGHT } },
    { text: "but have no data and no tools.", options: { color: AMBER, bold: true } },
  ], { x: 0.6, y: 5.85, w: 12.1, h: 0.6, fontSize: 22, objectName: "Fleet gap" });
  s.addNotes(
`[1:10–1:30 · The Challenge]
Cars have blind-spot warnings, automatic emergency calls and driver monitoring. E-bikes, which are far more exposed, have none of it.
And the delivery fleets carry the risk and the insurance costs, but they have no data and no tools.`);

  // ===== 5. Solution: one-liner ===========================================
  pres.addSection({ title: "2. Our Solution" });
  s = pres.addSlide({ masterName: "Image right dark", sectionTitle: "2. Our Solution" });
  s.addImage({ path: photo("device_handlebar"), x: 6.5, y: 0, w: W - 6.5, h: 7.5, sizing: { type: "cover", w: W - 6.5, h: 7.5 },
    altText: "RideGuard concept: a clip-on unit with a green-to-red LED bar on an e-bike handlebar", objectName: "Device photo" });
  heading(s, "2 · OUR SOLUTION", "One clip-on device for any e-bike or scooter");
  [
    [I.warn, "Warns before a crash", "Radar spots cars closing in from behind and in blind spots"],
    [I.sos, "Calls for help after one", "Automatic crash alert with the rider’s location"],
    [I.chart, "Helps prevent the next one", "Every near-miss and incident reaches the fleet’s dashboard"],
  ].forEach(([ic, h, d], i) => {
    const y = 2.55 + i * 1.3;
    iconCircle(s, 0.6, y, 0.8, AMBER, ic, `Benefit ${i + 1}`);
    text(s, h, { x: 1.65, y: y - 0.04, w: 4.6, h: 0.45, fontSize: 22, bold: true, color: LIGHT, fontFace: "Arial", objectName: `Benefit ${i + 1} title` });
    text(s, d, { x: 1.65, y: y + 0.44, w: 4.6, h: 0.7, fontSize: 16, color: MIST, objectName: `Benefit ${i + 1} text` });
  });
  text(s, "Concept render", { x: 10.7, y: 6.55, w: 2.0, h: 0.3, fontSize: 10, color: MIST, align: "right", objectName: "Render note" });
  s.addNotes(
`[1:30–2:10 · Our Solution]
RideGuard is a clip-on safety device for any e-bike or scooter.
It warns riders before a crash, calls for help after one, and gives fleets the data to prevent the next one.
The radar watches the road behind the rider, and the handlebar light bar turns green, yellow or red as a car closes in.`);

  // ===== 6. Solution: who it serves =======================================
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "2. Our Solution" });
  heading(s, "2 · OUR SOLUTION", "Built for riders, fleets, insurers and cities");
  [
    [I.rider, TEAL, "Riders", ["Rear-collision and blind-spot warnings on the handlebar",
      "A rear light that flashes at dangerous drivers", "Automatic crash alerts with location",
      "Speed-zone warnings near schools and sidewalks"]],
    [I.fleet, SLATE, "Fleets", ["Live map of every rider", "Rider safety scores",
      "Near-miss and incident reports", "Speed zones updated remotely"]],
    [I.city, MUTED, "Insurers & cities", ["Real riding-risk data", "Maps of danger hot spots"]],
  ].forEach(([ic, col, h, items], i) => {
    const x = 0.6 + i * 4.14;
    card(s, x, 1.9, 3.85, 4.6, LIGHT, `${h} card`);
    iconCircle(s, x + 0.35, 2.2, 0.8, col, ic, h);
    text(s, h, { x: x + 0.35, y: 3.2, w: 3.2, h: 0.5, fontSize: 21, bold: true, color: INK, fontFace: "Arial", objectName: `${h} title` });
    text(s, items.map((t, k) => ({ text: t, options: { bullet: { indent: 16 }, breakLine: k < items.length - 1 } })),
      { x: x + 0.35, y: 3.85, w: 3.25, h: 2.6, fontSize: 15, color: MUTED, paraSpaceAfter: 8, objectName: `${h} list` });
  });
  s.addNotes(
`[2:10–3:00 · Our Solution]
For the rider: radar rear-collision and blind-spot warnings on the handlebar, a rear light that flashes at dangerous drivers, automatic crash alerts with location, and speed-zone warnings near schools and sidewalks.
For the fleet: a dashboard with a live map, rider safety scores, near-miss and incident reports, and speed zones they can update remotely.
And for insurers and cities: real riding-risk data and maps of danger hot spots.`);

  // ===== 7. Competition table =============================================
  pres.addSection({ title: "3. Competition & Unique Value" });
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "3. Competition & Unique Value" });
  heading(s, "3 · COMPETITION", "Others cover a piece. RideGuard covers it all.");
  const Y = "✓", N = "✗";
  const hdr = ["Product", "Rear alerts", "Crash response", "Speed zones", "Fleet data", "Fits any bike", "Price"];
  const rows = [
    ["Segway Radar", Y, N, N, N, "✗ Segway only", "$100"],
    ["Garmin Varia", Y, N, N, N, Y, "$300"],
    ["Drover AI", N, "Partial", Y, Y, "Shared scooters", "B2B quote"],
    ["Rider Dome", Y, N, N, Y, "Motorcycles", "B2B quote"],
    ["RideGuard", Y, Y, Y, Y, Y, "<$100 + subscription"],
  ];
  const cell = (v, r, c) => {
    const us = r === rows.length - 1;
    const color = us ? LIGHT : v === Y ? TEAL : v === N || v.startsWith("✗") ? RED : INK;
    return { text: v, options: { color, bold: us || c === 0 || v === Y || v === N,
      fill: { color: us ? TEAL : LIGHT }, align: c === 0 ? "left" : "center",
      fontSize: v === Y || v === N ? 20 : 15 } };
  };
  s.addTable([
    hdr.map((h, c) => ({ text: h, options: { bold: true, color: LIGHT, fill: { color: SLATE }, align: c ? "center" : "left", fontSize: 15 } })),
    ...rows.map((r, ri) => r.map((v, c) => cell(v, ri, c))),
  ], { x: 0.6, y: 1.95, w: 12.13, colW: [2.2, 1.55, 1.7, 1.55, 1.55, 1.85, 1.73], rowH: 0.62,
    fontSize: 15, fontFace: "Calibri", valign: "middle", margin: [0.04, 0.1, 0.04, 0.14], border: { type: "solid", pt: 1, color: HEX.bg }, objectName: "Competition table" });
  iconCircle(s, 0.6, 5.95, 0.6, AMBER, I.bulb, "Takeaway");
  text(s, "Only RideGuard combines rider alerts, crash response, speed zones and fleet data, on any bike, for under $100.",
    { x: 1.4, y: 5.92, w: 11.3, h: 0.66, fontSize: 18, bold: true, color: INK, valign: "middle", objectName: "Takeaway text" });
  s.addNotes(
`[3:00–3:40 · Competition]
Here's the landscape. Segway's radar only works on Segways. Garmin Varia is a great bike radar, but it costs 300 dollars and it only warns. Drover AI does speed zones and fleet data for shared scooters. Rider Dome does alerts and fleet data for motorcycles.
Each covers one or two pieces. RideGuard is the only one that combines alerts, crash response, speed zones and fleet data, on any bike, for under 100 dollars.`);

  // ===== 8. Unique value ==================================================
  s = pres.addSlide({ masterName: "Content dark", sectionTitle: "3. Competition & Unique Value" });
  heading(s, "3 · UNIQUE VALUE", "Why RideGuard wins");
  card(s, 0.6, 1.95, 4.5, 4.6, AMBER, "Price card", { shadow: false });
  text(s, "PRICE", { x: 0.95, y: 2.25, w: 3.8, h: 0.35, fontSize: 14, bold: true, charSpacing: 3, color: INK, objectName: "Price eyebrow" });
  text(s, "<$100", { x: 0.95, y: 2.65, w: 3.8, h: 1.05, fontSize: 60, bold: true, color: INK, fontFace: "Arial", objectName: "Price" });
  text(s, "per device, plus $8–10 a month", { x: 0.95, y: 3.75, w: 3.8, h: 0.5, fontSize: 18, bold: true, color: INK, objectName: "Subscription" });
  s.addShape(pres.shapes.LINE, { x: 0.95, y: 4.5, w: 3.8, h: 0, line: { color: INK, width: 1 }, objectName: "Price rule" });
  text(s, [
    { text: "About ⅓ the price of camera systems", options: { bullet: { indent: 16 }, breakLine: true } },
    { text: "Costs ~$50–70 to build", options: { bullet: { indent: 16 } } },
  ], { x: 0.95, y: 4.7, w: 3.85, h: 1.3, fontSize: 16, color: INK, paraSpaceAfter: 8, objectName: "Price facts" });
  [
    [I.layers, "The full package", "Alerts, crash response, speed zones and fleet data in one device"],
    [I.anyBike, "Works on any bike", "Clips onto any e-bike or scooter, not locked to one brand"],
    [I.radar, "Radar first", "Works at night, in rain and in glare, with no privacy problems from filming people"],
    [I.shield, "Secure by design", "Signed updates, encryption and tamper detection, from a founder with a security background"],
  ].forEach(([ic, h, d], i) => {
    const y = 1.95 + i * 1.18;
    iconCircle(s, 5.5, y + 0.05, 0.7, TEAL, ic, h);
    text(s, h, { x: 6.45, y, w: 6.25, h: 0.42, fontSize: 20, bold: true, color: LIGHT, fontFace: "Arial", objectName: `${h} title` });
    text(s, d, { x: 6.45, y: y + 0.42, w: 6.25, h: 0.6, fontSize: 16, color: MIST, objectName: `${h} text` });
  });
  s.addNotes(
`[3:40–4:15 · Unique Value]
Why do we win? First, the full package: alerts, crash response, speed zones and fleet data in one device.
Second, price: it costs about 50 to 70 dollars to build, so we sell it under 100 dollars plus 8 to 10 dollars a month. That's about a third of the price of camera systems.
Third, it works on any bike. Fourth, we're radar first: it works at night, in rain and in glare, with no privacy problems from filming people.
And fifth, it's secure by design: signed updates, encryption and tamper detection.`);

  // ===== 9. How it works ==================================================
  pres.addSection({ title: "4. Demo" });
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "4. Demo" });
  heading(s, "4 · DEMO: HOW IT WORKS", "From radar to rider to dashboard");
  card(s, 0.6, 1.9, 4.6, 4.75, SLATE, "Rear unit frame");
  if (fs.existsSync(photo("device_rear"))) {
    s.addImage({ path: photo("device_rear"), x: 0.75, y: 2.05, w: 4.3, h: 3.9, sizing: { type: "cover", w: 4.3, h: 3.9 },
      altText: "RideGuard concept: rear unit with radar window and red tail light on a seat post", objectName: "Rear unit photo" });
  }
  text(s, "Rear unit: radar + tail light (concept render)", { x: 0.85, y: 6.08, w: 4.1, h: 0.4, fontSize: 14,
    color: MIST, valign: "middle", objectName: "Rear unit caption" });
  const steps = [
    [I.radar, "Sense", "The radar measures each car’s distance and closing speed"],
    [I.chip, "Compute", "The ESP32 turns that into seconds until impact"],
    [I.bell, "Warn", "Handlebar LEDs go green → yellow → red, the buzzer sounds, the rear light flashes"],
    [I.cloud, "Report", "The cellular module sends every event to the cloud dashboard"],
  ];
  s.addShape(pres.shapes.LINE, { x: 5.95, y: 2.4, w: 0, h: 3.55, line: { color: MIST, width: 2 }, objectName: "Flow line" });
  steps.forEach(([ic, h, d], i) => {
    const y = 1.95 + i * 1.18;
    iconCircle(s, 5.6, y + 0.05, 0.7, i === 2 ? AMBER : TEAL, ic, h);
    text(s, `${i + 1}  ${h}`, { x: 6.6, y, w: 6.1, h: 0.42, fontSize: 20, bold: true, color: INK, fontFace: "Arial", objectName: `Step ${i + 1} title` });
    text(s, d, { x: 6.6, y: y + 0.42, w: 6.1, h: 0.6, fontSize: 16, color: MUTED, objectName: `Step ${i + 1} text` });
  });
  s.addNotes(
`[4:15–4:40 · Demo: how it works]
How does it work, in one sentence? The radar measures each car's distance and closing speed, the ESP32 turns that into seconds until impact, and the cellular module sends every event to the cloud dashboard.
Let me show you.`);

  // ===== 10. Live demo ====================================================
  s = pres.addSlide({ masterName: "Content dark", sectionTitle: "4. Demo" });
  heading(s, "4 · LIVE DEMO", "Three moments, live on stage");
  [
    ["01", "Approaching car", "Roll a cart toward the radar.", "LEDs go green → yellow → red, the buzzer sounds and the rear light flashes."],
    ["02", "Crash", "Drop or shake the unit.", "A 30-second “I’m OK” countdown starts. No press, and a crash alert with location appears on the dashboard."],
    ["03", "Dashboard", "Open the fleet view.", "The near-miss log, the rider score updating, and a speed zone drawn on the map."],
  ].forEach(([n, h, act, see], i) => {
    const x = 0.6 + i * 4.14;
    card(s, x, 1.95, 3.85, 4.1, LIGHT, `Demo ${n} card`, { transparency: 90, shadow: false });
    text(s, n, { x: x + 0.35, y: 2.2, w: 1.5, h: 0.75, fontSize: 40, bold: true, color: AMBER, fontFace: "Arial", objectName: `Demo ${n} number` });
    text(s, h, { x: x + 0.35, y: 3.0, w: 3.2, h: 0.5, fontSize: 22, bold: true, color: LIGHT, fontFace: "Arial", objectName: `Demo ${n} title` });
    text(s, [
      { text: "Do: ", options: { bold: true, color: TEAL_LT } }, { text: act, options: { color: LIGHT, breakLine: true } },
      { text: "See: ", options: { bold: true, color: TEAL_LT } }, { text: see, options: { color: LIGHT } },
    ], { x: x + 0.35, y: 3.65, w: 3.2, h: 2.25, fontSize: 16, paraSpaceAfter: 10, objectName: `Demo ${n} text` });
  });
  s.addImage({ data: I.chipMist, x: 0.6, y: 6.33, w: 0.36, h: 0.36, altText: "", objectName: "Prototype icon" });
  text(s, "Prototype: ESP32 · radar · motion sensor · handlebar LEDs · buzzer · cellular module",
    { x: 1.1, y: 6.3, w: 11.6, h: 0.42, fontSize: 16, color: MIST, valign: "middle", objectName: "Prototype parts" });
  s.addNotes(
`[4:40–6:00 · Live demo]
(Prototype on stage: ESP32, radar, motion sensor, handlebar LEDs. Dashboard on screen.)
1. Approaching car: roll a cart or bike toward the radar. The LEDs go green, yellow, red, the buzzer sounds and the rear light flashes.
2. Crash: drop or shake the unit. The 30-second "I'm OK" countdown starts. Don't press it, and the crash alert with the location appears live on the dashboard.
3. Dashboard: show the near-miss log, the rider score updating, and a speed zone drawn on the map.
TIP: the radar is tuned for vehicles, so a person walking toward it may not trigger it reliably. Use something faster, and keep a recorded video as a backup.`);

  // ===== 11. Roadmap ======================================================
  pres.addSection({ title: "5. Roadmap" });
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "5. Roadmap" });
  heading(s, "5 · ROADMAP", "From prototype to European cities in two years");
  const phases = [
    ["MONTHS 0–3", "Prototype", ["Working prototype", "First talks with delivery fleets (Wolt, local couriers)"]],
    ["MONTHS 3–6", "Tel Aviv pilot", ["50 bikes with one Tel Aviv fleet", "Measure near-misses, crashes and rider feedback"]],
    ["MONTHS 6–12", "Certify and sell", ["CE/FCC and Ministry of Communications certification", "Event-camera version (V1.5)", "First paying fleets", "Seed round"]],
    ["YEAR 2", "Scale", ["First insurer partnership and data offering", "Expansion to European delivery cities", "“Pro” camera module"]],
  ];
  s.addShape(pres.shapes.LINE, { x: 0.9, y: 2.55, w: 11.5, h: 0, line: { color: MIST, width: 2 }, objectName: "Timeline" });
  phases.forEach(([when, h, items], i) => {
    const x = 0.6 + i * 3.1, key = i === 1;
    text(s, when, { x, y: 1.95, w: 2.85, h: 0.35, fontSize: 14, bold: true, charSpacing: 2, color: key ? INK : TEAL, objectName: `Phase ${i + 1} when` });
    s.addShape(pres.shapes.OVAL, { x: x + 0.02, y: 2.4, w: 0.3, h: 0.3, fill: { color: key ? AMBER : TEAL }, line: { color: BG, width: 3 }, objectName: `Phase ${i + 1} dot` });
    card(s, x, 2.95, 2.85, 3.25, key ? AMBER : LIGHT, `Phase ${i + 1} card`);
    text(s, h, { x: x + 0.25, y: 3.15, w: 2.4, h: 0.45, fontSize: 20, bold: true, color: INK, fontFace: "Arial", objectName: `Phase ${i + 1} title` });
    text(s, items.map((t, k) => ({ text: t, options: { bullet: { indent: 14 }, breakLine: k < items.length - 1 } })),
      { x: x + 0.25, y: 3.7, w: 2.45, h: 2.4, fontSize: 14, color: key ? INK : MUTED, paraSpaceAfter: 6, objectName: `Phase ${i + 1} list` });
  });
  iconCircle(s, 0.6, 6.33, 0.5, AMBER, I.bulb, "Proof point");
  text(s, [
    { text: "Key proof point: ", options: { bold: true, color: INK } },
    { text: "the Tel Aviv pilot’s data feeds certification, the first sales and the seed round.", options: { color: INK } },
  ], { x: 1.25, y: 6.3, w: 11.4, h: 0.55, fontSize: 17, valign: "middle", objectName: "Proof point text" });
  s.addNotes(
`[6:00–6:45 · Roadmap]
In the next three months: a working prototype and first conversations with delivery fleets like Wolt and local couriers.
Months 3 to 6: a pilot on 50 bikes with one Tel Aviv fleet, measuring near-misses, crashes and rider feedback.
Months 6 to 12: certification, an event-camera version, our first paying fleets, and a seed round.
In year two: our first insurer partnership, expansion to European delivery cities, and a Pro camera module.
The Tel Aviv pilot is the key proof point: its data feeds certification, the first sales and the seed round.`);

  // ===== 12. Closing ======================================================
  s = pres.addSlide({ masterName: "Full bleed", sectionTitle: "5. Roadmap" });
  s.addImage({ path: photo("closing_riders"), x: 0, y: 0, w: W, h: 7.5, sizing: { type: "cover", w: W, h: 7.5 },
    altText: "Two delivery riders on e-bikes in a protected bike lane at golden hour", objectName: "Closing photo" });
  s.addImage({ data: fadeTop, x: 0, y: 0, w: W, h: 7.5, altText: "", objectName: "Shade" });
  text(s, "“Cars got smart safety decades ago. RideGuard brings it to the two-wheelers that need it most, starting with the riders who deliver our dinner.”",
    { x: 1.2, y: 0.75, w: 10.93, h: 1.9, fontSize: 28, bold: true, color: LIGHT, align: "center", valign: "middle", fontFace: "Arial", objectName: "Closing line" });
  text(s, "RideGuard  ·  Thank you", { x: 1.2, y: 2.8, w: 10.93, h: 0.55, fontSize: 22, bold: true, color: AMBER,
    align: "center", charSpacing: 2, objectName: "Sign-off" });
  s.addNotes(
`[6:45–7:00 · Closing]
Cars got smart safety decades ago. RideGuard brings it to the two-wheelers that need it most, starting with the riders who deliver our dinner.
Thank you.`);

  await pres.writeFile({ fileName: OUT });
  const { applyTheme } = require(APPLY_THEME);
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
}

build().catch((e) => { console.error(e); process.exit(1); });
