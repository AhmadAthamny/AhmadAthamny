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
const OUT = path.join(ROOT, "RideGuard_Pitch_v2.pptx"); // v1 kept as RideGuard_Pitch.pptx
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

// Section header: a filled pill ("1 · The Challenge") above the slide title.
const LIGHT_L = { dark: false, x: 0.6 }, DARK_L = { dark: true, x: 0.6 }, IMG_LEFT_L = { dark: false, x: 6.2 };
function heading(slide, section, title, at = LIGHT_L) {
  const w = 0.45 + section.length * 0.14;
  slide.addText(section, { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.25, x: at.x, y: 0.4, w, h: 0.52,
    fill: { color: at.dark ? AMBER : TEAL }, line: { type: "none" }, color: at.dark ? INK : LIGHT,
    fontSize: 20, bold: true, fontFace: "Arial", align: "center", valign: "middle", margin: 0, objectName: "Section header" });
  slide.addText(title, { placeholder: "title" });
}

// Solution-section progress tracker: (1) On the road (2) In the cloud (3) On the dashboard.
const STEPS = ["On the road", "In the cloud", "On the dashboard"];
function tracker(slide, active) {
  let x = 3.65;
  STEPS.forEach((label, i) => {
    const on = i === active;
    slide.addText(String(i + 1), { shape: pres.shapes.OVAL, x, y: 0.5, w: 0.36, h: 0.36,
      fill: { color: on ? AMBER : LIGHT }, line: { color: on ? AMBER : MIST, width: 1 }, color: on ? INK : MUTED,
      fontSize: 13, bold: true, fontFace: "Arial", align: "center", valign: "middle", margin: 0, objectName: `Step ${i + 1} dot` });
    const w = label.length * 0.118 + 0.1;
    slide.addText(label, { isTextBox: true, x: x + 0.45, y: 0.5, w, h: 0.36, fontSize: 15, bold: on, color: on ? INK : MUTED,
      valign: "middle", margin: 0, objectName: `Step ${i + 1} label` });
    x += 0.45 + w + 0.35;
  });
}

// ---------------------------------------------------------------- layouts --
function layout(title, dark, x, w, titleH = 0.9) {
  const fg = dark ? LIGHT : INK;
  pres.defineSlideMaster({
    title,
    background: { color: dark ? HEX.slate : HEX.bg },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x, y: 1.1, w, h: titleH, fontSize: 32,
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
    tower: [Fa.FaTowerCell, HEX.light], lock: [Fa.FaLock, HEX.light], gears: [Fa.FaGears, HEX.light],
    db: [Fa.FaDatabase, HEX.light], plug: [Fa.FaPlug, HEX.light], mapdot: [Fa.FaMapLocationDot, HEX.light],
    rank: [Fa.FaRankingStar, HEX.light], route: [Fa.FaRoute, HEX.light], lockInk: [Fa.FaLock, HEX.ink],
  };
  for (const [k, [comp, hex]] of Object.entries(iconSpec)) I[k] = await icon(comp, hex);
  const fadeLeft = await gradient("left", 1600, 900, true, [["0%", 0.94], ["45%", 0.82], ["70%", 0.15], ["100%", 0]]);
  const fadeEdgeL = await gradient("edgeL", 400, 1000, true, [["0%", 1], ["100%", 0]]);
  const fadeEdgeT = await gradient("edgeT", 1600, 200, false, [["0%", 1], ["100%", 0]]);
  const fadeEdgeR = await gradient("edgeR", 400, 1000, true, [["0%", 0], ["100%", 1]]);
  const fadeEdgeB = await gradient("edgeB", 1600, 200, false, [["0%", 0], ["100%", 0.9]]);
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
  heading(s, "1 · The Challenge", "About 10 Israelis are hurt on e‑scooters every day", IMG_LEFT_L);
  const stats = [
    ["3,912", RED, "scooter-riding casualties treated by Magen David Adom in 2025, about 10 a day"],
    ["16–24", INK, "age of the largest group: young men, the typical delivery rider"],
    ["8+ hrs", INK, "a day in traffic for delivery riders, with no safety technology at all"],
  ];
  stats.forEach(([n, col, label], i) => {
    const y = 2.6 + i * 1.25;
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
  heading(s, "1 · The Challenge", "Delivery is booming while roads get deadlier");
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
  text(s, "growth expected by 2034 in e-bike delivery", { x: 5.45, y: 4.05, w: 2.3, h: 1.6,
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
  heading(s, "1 · The Challenge", "Cars got safety tech. E-bikes got nothing.", DARK_L);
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
  heading(s, "2 · Our Solution", "One clip-on device for any e-bike or scooter", DARK_L);
  [
    [I.warn, "Warns before a crash", "Radar spots cars closing in from behind and in blind spots"],
    [I.sos, "Calls for help after one", "Automatic crash alert with the rider’s location"],
    [I.chart, "Helps prevent the next one", "Every near-miss and incident reaches the fleet’s dashboard"],
  ].forEach(([ic, h, d], i) => {
    const y = 2.8 + i * 1.22;
    iconCircle(s, 0.6, y, 0.8, AMBER, ic, `Benefit ${i + 1}`);
    text(s, h, { x: 1.65, y: y - 0.04, w: 4.6, h: 0.45, fontSize: 22, bold: true, color: LIGHT, fontFace: "Arial", objectName: `Benefit ${i + 1} title` });
    text(s, d, { x: 1.65, y: y + 0.44, w: 4.6, h: 0.7, fontSize: 16, color: MIST, objectName: `Benefit ${i + 1} text` });
  });
  text(s, "Concept render", { x: 10.7, y: 6.55, w: 2.0, h: 0.3, fontSize: 10, color: MIST, align: "right", objectName: "Render note" });
  s.addNotes(
`[1:30–2:00 · Our Solution]
RideGuard is a clip-on safety device for any e-bike or scooter.
It warns riders before a crash, calls for help after one, and gives fleets the data to prevent the next one.
The radar watches the road behind the rider, and the handlebar light bar turns green, amber or red as a car closes in.`);

  // ===== 6. Solution: what's inside the device ===========================
  s = pres.addSlide({ masterName: "Content dark", sectionTitle: "2. Our Solution" });
  heading(s, "2 · Our Solution", "What’s inside RideGuard", DARK_L);
  text(s, "Six parts, under $70 to build", { x: 0.6, y: 1.68, w: 4.0, h: 0.36, fontSize: 18, color: MIST, objectName: "Subtitle" });
  // Exploded render: 1536x1024 px placed at (IX, IY), IS inches per pixel; soft slate fades blend its edges.
  const IX = 4.6, IY = 1.68, IW = W - IX, IS = IW / 1536, IH = 1024 * IS;
  s.addImage({ path: photo("exploded_device"), x: IX, y: IY, w: IW, h: IH, altText:
    "Exploded concept render of the RideGuard device: lid with radar window and red tail light, radar board, processor board, LTE and GPS module, motion sensor, battery and matching bottom housing",
    objectName: "Exploded render" });
  s.addImage({ data: fadeEdgeL, x: IX, y: IY, w: 1.6, h: IH, altText: "", objectName: "Left fade" });
  s.addImage({ data: fadeEdgeT, x: IX, y: IY, w: IW, h: 0.8, altText: "", objectName: "Top fade" });
  s.addImage({ data: fadeEdgeB, x: IX, y: 6.6, w: IW, h: 0.9, altText: "", objectName: "Bottom fade" });
  const px = (x, y) => [IX + x * IS, IY + y * IS];
  [
    ["Tail light + radar window", "flashes at dangerous drivers", px(866, 190), "~$8"],
    ["24 GHz radar", "sees cars coming from behind", px(913, 310), "~$15"],
    ["ESP32 processor", "decides what’s a threat", px(1000, 400), "~$4"],
    ["LTE + GPS module", "sends location and alerts", px(900, 520), "~$15"],
    ["Motion sensor", "detects crashes and falls", px(943, 618), "~$2"],
    ["Backup battery", "keeps working if the bike dies", px(900, 690), "~$5"],
  ].forEach(([name, desc, [tx, ty], price], i) => {
    const y = 2.25 + i * 0.7;
    text(s, price, { x: 3.55, y: y + 0.01, w: 0.8, h: 0.32, fontSize: 16, bold: true, color: AMBER, align: "right",
      fontFace: "Arial", objectName: `Price ${i + 1}` });
    text(s, [
      { text: name, options: { bold: true, fontSize: 16, color: LIGHT, fontFace: "Arial", breakLine: true } },
      { text: desc, options: { fontSize: 14, color: MIST } },
    ], { x: 0.6, y, w: 3.75, h: 0.6, objectName: `Label ${i + 1}` });
    const x1 = 4.45, y1 = y + 0.14;
    s.addShape(pres.shapes.LINE, { x: x1, y: Math.min(y1, ty), w: tx - x1, h: Math.abs(ty - y1),
      flipV: ty < y1, line: { color: AMBER, width: 1 }, objectName: `Leader ${i + 1}` });
    s.addShape(pres.shapes.OVAL, { x: tx - 0.05, y: ty - 0.05, w: 0.1, h: 0.1, fill: { color: AMBER },
      line: { type: "none" }, objectName: `Leader ${i + 1} end` });
  });
  text(s, [
    { text: "~$50–70 in parts → ", options: { color: AMBER } },
    { text: "sold to fleets for under $100", options: { color: LIGHT } },
  ], { x: 0.6, y: 6.45, w: 5.8, h: 0.42, fontSize: 18, bold: true, valign: "middle", objectName: "Cost line" });
  text(s, "Concept render", { x: 10.7, y: 6.55, w: 2.0, h: 0.3, fontSize: 10, color: INK, align: "right", objectName: "Render note" });
  s.addNotes("[2:00–2:30 · Our Solution: what’s inside]\nHere’s what’s inside. A radar that sees cars behind you, a small processor that decides what’s dangerous, and a cellular chip that calls for help. All of it costs us under 70 dollars. Now let’s see how it all fits together.");

  // ===== 6. Solution overview: road -> cloud -> dashboards ================
  s = pres.addSlide({ masterName: "Content dark", sectionTitle: "2. Our Solution" });
  heading(s, "2 · Our Solution", "From every ride to every dashboard", DARK_L);
  // telemetry_flow.png is 1536x1024; show px x 0-1490, y 185-835 at FK inches per px.
  const FK = 0.0063, FX = 0.45, FY = 2.25, FW = 1490 * FK, FH = 650 * FK;
  s.addImage({ path: photo("telemetry_flow"), x: FX, y: FY, w: 1536 * FK, h: 1024 * FK,
    sizing: { type: "crop", x: 0, y: 185 * FK, w: FW, h: FH },
    altText: "Many delivery riders in a city send data streams into one central cloud, which feeds three dashboards: a fleet map, risk charts and a city heat map of hot spots",
    objectName: "Telemetry flow" });
  s.addImage({ data: fadeEdgeL, x: FX, y: FY, w: 0.6, h: FH, altText: "", objectName: "Fade left" });
  s.addImage({ data: fadeEdgeR, x: FX + FW - 0.3, y: FY, w: 0.3, h: FH, altText: "", objectName: "Fade right" });
  s.addImage({ data: fadeEdgeT, x: FX, y: FY, w: FW, h: 0.45, altText: "", objectName: "Fade top" });
  s.addImage({ data: fadeEdgeB, x: FX, y: FY + FH - 0.5, w: FW, h: 0.5, altText: "", objectName: "Fade bottom" });
  const fp = (x, y) => [FX + x * FK, FY + (y - 185) * FK];
  // three zones split by dashed dividers, each with a numbered header
  const D1 = fp(770, 0)[0], D2 = fp(1115, 0)[0];
  [D1, D2].forEach((x, k) => s.addShape(pres.shapes.LINE, { x, y: 1.8, w: 0, h: FY + FH - 1.8,
    line: { color: MIST, width: 1.25, dashType: "dash" }, objectName: `Divider ${k + 1}` }));
  [[0.6, "On the road"], [D1 + 0.15, "In the cloud"], [D2 + 0.15, "On the dashboard"]].forEach(([x, label], k) => {
    s.addText(String(k + 1), { shape: pres.shapes.OVAL, x, y: 1.8, w: 0.38, h: 0.38, fill: { color: AMBER },
      line: { type: "none" }, color: INK, fontSize: 15, bold: true, fontFace: "Arial", align: "center", valign: "middle",
      margin: 0, objectName: `Zone ${k + 1} number` });
    text(s, label, { x: x + 0.5, y: 1.8, w: 2.4, h: 0.38, fontSize: 18, bold: true, color: LIGHT, fontFace: "Arial",
      valign: "middle", objectName: `Zone ${k + 1} title` });
  });
  s.addText("RideGuard cloud", { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.18, x: fp(800, 0)[0], y: fp(0, 548)[1],
    w: 1.85, h: 0.4, fill: { color: SLATE, transparency: 15 }, line: { color: TEAL_LT, width: 1 }, color: LIGHT,
    fontSize: 15, bold: true, fontFace: "Arial", align: "center", valign: "middle", margin: 0, objectName: "Cloud label" });
  [
    ["Fleets", "Live map and rider safety scores", 300],
    ["Insurers", "Real riding-risk data", 485],
    ["Cities", "Maps of danger hot spots", 660],
  ].forEach(([h, d, py]) => {
    text(s, [
      { text: h, options: { bold: true, fontSize: 20, color: LIGHT, fontFace: "Arial", breakLine: true } },
      { text: d, options: { fontSize: 15, color: MIST } },
    ], { x: 10.0, y: fp(0, py)[1] - 0.38, w: 2.8, h: 0.8, objectName: `${h} caption` });
  });
  text(s, [
    { text: "Every near-miss ", options: { color: LIGHT } },
    { text: "makes the risk map better for everyone.", options: { color: AMBER } },
  ], { x: 0.6, y: 6.45, w: 12.1, h: 0.42, fontSize: 20, bold: true, valign: "middle", objectName: "Takeaway" });
  s.addNotes(
`[2:30–2:55 · Our Solution: the whole system]
Here's RideGuard in one picture, in three parts.
1. On the road: every rider's device watches the traffic behind them and sends every ride, near-miss and crash.
2. In the cloud: all of it arrives in the RideGuard cloud.
3. On the dashboard: the cloud feeds three customers. Fleets get a live map and rider safety scores, insurers get real riding-risk data, and cities get maps of danger hot spots.
Every near-miss makes the risk map better for everyone. Let me zoom in on each part, starting on the road.`);

  // ===== 7. Solution ①: on the road (one near-miss) =========================
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "2. Our Solution" });
  heading(s, "2 · Our Solution", "One near-miss, caught in time");
  tracker(s, 0);
  // Scene image (1536x1024 px) with numbered badges pinned to its features.
  const SX = 0.6, SY = 1.85, SH = 4.85, SW = SH * 1.5, SS = SW / 1536;
  s.addImage({ path: photo("solution_scene"), x: SX, y: SY, w: SW, h: SH, altText:
    "Top-down street scene: a delivery rider about to turn left across the car lane at an intersection, while a car, highlighted in red, comes up fast behind and to the left; radar waves spread backward from the bike to the car; the handlebar device and rear light glow red and data streams to a cloud",
    objectName: "Solution scene" });
  const steps6 = [
    ["Radar spots the car", "A car is closing fast in the lane the rider is about to cross", [780, 800]],
    ["The light turns red", "The rider waits instead of turning, and the rear light flashes at the driver", [830, 505]],
    ["The cloud gets the event", "The near-miss is sent to the RideGuard cloud in real time", [1365, 200]],
  ];
  card(s, 8.25, SY, 4.48, SH, LIGHT, "Steps card");
  steps6.forEach(([h, d, [bx, by]], i) => {
    const n = "ABC"[i];
    // badge on the image
    s.addText(n, { shape: pres.shapes.OVAL, x: SX + bx * SS - 0.19, y: SY + by * SS - 0.19, w: 0.38, h: 0.38,
      fill: { color: AMBER }, line: { color: LIGHT, width: 1.5 }, color: INK, fontSize: 15, bold: true, fontFace: "Arial",
      align: "center", valign: "middle", margin: 0, objectName: `Badge ${n}` });
    // matching row in the card
    const y = SY + 0.35 + i * 1.5;
    s.addText(n, { shape: pres.shapes.OVAL, x: 8.55, y, w: 0.5, h: 0.5, fill: { color: AMBER }, line: { type: "none" },
      color: INK, fontSize: 18, bold: true, fontFace: "Arial", align: "center", valign: "middle", margin: 0, objectName: `Step ${n} badge` });
    text(s, h, { x: 9.25, y: y + 0.02, w: 3.3, h: 0.45, fontSize: 20, bold: true, color: INK, fontFace: "Arial", objectName: `Step ${n} title` });
    text(s, d, { x: 9.25, y: y + 0.5, w: 3.3, h: 0.85, fontSize: 15, color: MUTED, objectName: `Step ${n} text` });
  });
  s.addNotes(
`[2:55–3:30 · Our Solution ① On the road: one near-miss, caught in time]
Let me show you one near-miss from start to finish.
A delivery rider is about to turn left at the next intersection, to reach a customer. To do that, they have to cross the car lane.
A. What they can't see: a car coming up fast behind them, in their blind spot. RideGuard's rear radar sees it and measures its distance and closing speed.
B. The handlebar light turns red. The rider waits instead of turning, and the rear light flashes at the driver. The car passes, and nothing happens.
C. The event goes straight to the cloud.
Next: where that event goes.`);

  // ===== 8. Solution ②: in the cloud (architecture) =======================
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "2. Our Solution" });
  heading(s, "2 · Our Solution", "Inside the RideGuard cloud");
  tracker(s, 1);
  const stages = [
    [I.tower, "Devices", 1.85, ["RideGuard units send events over LTE", "Rides, near-misses and crashes"]],
    [I.lock, "Authentication gateway", 2.25, ["Each device signs in with its own certificate", "Unknown or tampered devices are rejected"]],
    [I.gears, "Event processing", 2.6, ["Check and remove duplicates", "Add the street, speed zone and time of day", "Tag as near-miss, crash or speeding"]],
    [I.db, "Storage", 2.6, ["Time-series store: ride data", "Event database: incidents", "Map index: hot spots", "Personal details removed before sharing"]],
    [I.plug, "APIs to dashboards", 1.85, ["Fleets, insurers and cities each get their own secure view"]],
  ];
  let cx = 0.6;
  stages.forEach(([ic, h, w, items], k) => {
    const y = 1.95, hh = 3.85;
    card(s, cx, y, w, hh, LIGHT, `${h} card`);
    iconCircle(s, cx + 0.2, y + 0.22, 0.6, k === 1 ? AMBER : TEAL, ic, h);
    text(s, String(k + 1), { x: cx + w - 0.55, y: y + 0.22, w: 0.35, h: 0.4, fontSize: 18, bold: true, color: MIST,
      align: "right", fontFace: "Arial", objectName: `${h} number` });
    text(s, h, { x: cx + 0.2, y: y + 0.95, w: w - 0.35, h: 0.62, fontSize: 17, bold: true, color: INK, fontFace: "Arial",
      objectName: `${h} title` });
    text(s, items.map((t, n) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: n < items.length - 1 } })),
      { x: cx + 0.2, y: y + 1.65, w: w - 0.32, h: hh - 1.8, fontSize: 15, color: MUTED, paraSpaceAfter: 6, objectName: `${h} list` });
    if (k < stages.length - 1) s.addShape(pres.shapes.RIGHT_ARROW, { x: cx + w + 0.03, y: y + 0.4, w: 0.18, h: 0.26,
      fill: { color: AMBER }, line: { type: "none" }, objectName: `Arrow ${k + 1}` });
    cx += w + 0.24;
  });
  iconCircle(s, 0.6, 6.12, 0.5, AMBER, I.lockInk, "Security");
  text(s, [
    { text: "Secure from the device to the dashboard: ", options: { bold: true, color: INK } },
    { text: "encrypted links, signed updates, tamper detection.", options: { color: MUTED } },
  ], { x: 1.25, y: 6.12, w: 11.4, h: 0.5, fontSize: 18, valign: "middle", objectName: "Security line" });
  s.addNotes(
`[3:30–4:00 · Our Solution ② In the cloud]
Here's where that near-miss goes, in five steps.
1. The device sends the event over LTE.
2. It enters through an authentication gateway. Every device signs in with its own certificate, so fake or tampered devices are rejected.
3. Event processing checks the event, removes duplicates, adds context like the street, the speed zone and the time of day, and tags it as a near-miss, a crash or speeding.
4. It's stored in the right place: ride data in a time-series store, incidents in an event database, and hot spots in a map index. Personal details are removed before anything is shared with insurers or cities.
5. APIs give each customer their own secure view.
It's secure from the device to the dashboard.`);

  // ===== 9. Solution ③: on the dashboard ==================================
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "2. Our Solution" });
  heading(s, "2 · Our Solution", "What a fleet manager sees");
  tracker(s, 2);
  { const DK = 9.24 / 1334, DW = 1334 * DK, DH = 730 * DK;
    card(s, 0.6, 1.85, DW, DH, LIGHT, "Dashboard frame");
    s.addImage({ path: photo("dashboard_screen"), x: 0.6, y: 1.85, w: 1600 * DK, h: 1000 * DK,
      sizing: { type: "crop", x: 238 * DK, y: 140 * DK, w: DW, h: DH }, altText:
      "RideGuard fleet dashboard mockup: summary tiles (48 active riders, 17 near-misses today, 0 crashes, average safety score 82), a live map with riders, hot spots and a school speed zone, an alerts feed and a rider safety-score table",
      objectName: "Dashboard screen" }); }
  [
    [I.mapdot, "Live map", "Every rider, hot spot and speed zone in real time"],
    [I.bell, "Instant alerts", "Near-misses, crashes and speeding as they happen"],
    [I.rank, "Safety scores", "Coach riders before something happens"],
    [I.route, "Speed zones", "Draw a zone once, and every device updates"],
  ].forEach(([ic, h, d], k) => {
    const y = 1.9 + k * 1.22;
    iconCircle(s, 10.05, y + 0.02, 0.5, TEAL, ic, h);
    text(s, h, { x: 10.7, y, w: 2.05, h: 0.36, fontSize: 17, bold: true, color: INK, fontFace: "Arial", objectName: `${h} title` });
    text(s, d, { x: 10.7, y: y + 0.38, w: 2.05, h: 0.78, fontSize: 14, color: MUTED, objectName: `${h} text` });
  });
  text(s, "Illustrative data", { x: 7.84, y: 1.5, w: 2.0, h: 0.28, fontSize: 11, color: MUTED, align: "right", objectName: "Data note" });
  s.addNotes(
`[4:00–4:30 · Our Solution ③ On the dashboard]
And this is what the fleet manager sees.
At the top: active riders, near-misses today, crashes and the fleet's average safety score.
The live map shows every rider, the hot spots and the speed zones. Here's Rider 12's near-miss from a minute ago.
Next to it, alerts as they happen, and every rider's safety score, so the fleet can coach riders before something happens.
Speed zones are drawn once, and every device updates remotely.
(The numbers on screen are illustrative.)`);

  // ===== 7. Competition table =============================================
  pres.addSection({ title: "3. Competition & Unique Value" });
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "3. Competition & Unique Value" });
  heading(s, "3 · Competition", "Others cover a piece. RideGuard covers it all.");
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
  text(s, "Only RideGuard combines alerts, crash response, speed zones and fleet data, on any bike, under $100.",
    { x: 1.4, y: 5.92, w: 11.3, h: 0.66, fontSize: 18, bold: true, color: INK, valign: "middle", objectName: "Takeaway text" });
  s.addNotes(
`[4:30–5:10 · Competition]
Here's the landscape. Segway's radar only works on Segways. Garmin Varia is a great bike radar, but it costs 300 dollars and it only warns. Drover AI does speed zones and fleet data for shared scooters. Rider Dome does alerts and fleet data for motorcycles.
Each covers one or two pieces. RideGuard is the only one that combines alerts, crash response, speed zones and fleet data, on any bike, for under 100 dollars.`);

  // ===== 8. Unique value ==================================================
  s = pres.addSlide({ masterName: "Content dark", sectionTitle: "3. Competition & Unique Value" });
  heading(s, "3 · Unique Value", "Why RideGuard wins", DARK_L);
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
`[5:10–5:45 · Unique Value]
Why do we win? First, the full package: alerts, crash response, speed zones and fleet data in one device.
Second, price: it costs about 50 to 70 dollars to build, so we sell it under 100 dollars plus 8 to 10 dollars a month. That's about a third of the price of camera systems.
Third, it works on any bike. Fourth, we're radar first: it works at night, in rain and in glare, with no privacy problems from filming people.
And fifth, it's secure by design: signed updates, encryption and tamper detection.
(Now switch to the live demo: approaching car, crash, dashboard.)`);

  // ===== 9. Roadmap ======================================================
  pres.addSection({ title: "4. Roadmap" });
  s = pres.addSlide({ masterName: "Content light", sectionTitle: "4. Roadmap" });
  heading(s, "4 · Roadmap", "From prototype to European cities in two years");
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
    card(s, x, 2.95, 2.85, 2.6, key ? AMBER : LIGHT, `Phase ${i + 1} card`);
    text(s, h, { x: x + 0.25, y: 3.15, w: 2.4, h: 0.45, fontSize: 20, bold: true, color: INK, fontFace: "Arial", objectName: `Phase ${i + 1} title` });
    text(s, items.map((t, k) => ({ text: t, options: { bullet: { indent: 14 }, breakLine: k < items.length - 1 } })),
      { x: x + 0.25, y: 3.7, w: 2.45, h: 1.75, fontSize: 14, color: key ? INK : MUTED, paraSpaceAfter: 6, objectName: `Phase ${i + 1} list` });
  });
  iconCircle(s, 0.6, 5.93, 0.5, AMBER, I.bulb, "Proof point");
  text(s, [
    { text: "Key proof point: ", options: { bold: true, color: INK } },
    { text: "the Tel Aviv pilot’s data feeds certification, the first sales and the seed round.", options: { color: INK } },
  ], { x: 1.25, y: 5.9, w: 11.4, h: 0.55, fontSize: 17, valign: "middle", objectName: "Proof point text" });
  s.addNotes(
`[After the live demo, ~45 s · Roadmap]
In the next three months: a working prototype and first conversations with delivery fleets like Wolt and local couriers.
Months 3 to 6: a pilot on 50 bikes with one Tel Aviv fleet, measuring near-misses, crashes and rider feedback.
Months 6 to 12: certification, an event-camera version, our first paying fleets, and a seed round.
In year two: our first insurer partnership, expansion to European delivery cities, and a Pro camera module.
The Tel Aviv pilot is the key proof point: its data feeds certification, the first sales and the seed round.

Closing line: Cars got smart safety decades ago. RideGuard brings it to the two-wheelers that need it most, starting with the riders who deliver our dinner. Thank you.`);

  // ===== 14. Q&A ===========================================================
  pres.addSection({ title: "Closing" });
  s = pres.addSlide({ masterName: "Full bleed", sectionTitle: "Closing" });
  text(s, "Q&A", { x: 0.6, y: 2.45, w: 12.13, h: 2.1, fontSize: 140, bold: true, color: LIGHT, fontFace: "Arial",
    align: "center", valign: "middle", objectName: "Q&A" });
  s.addNotes(
`[Q&A · 3 min]
Prepared answers:
"Why won't Rider Dome or Drover just do this?" They're built on cameras and aimed at motorcycles or shared scooters. Our low-cost radar approach that fits any e-bike is a different product at a different price.
"How do you deal with false alarms?" Firmware filtering using the bike's own speed and turning, then tuning with real data from the pilot.
"Who pays?" Fleets pay a subscription; insurers can subsidize devices in exchange for data and lower claims.
"Why no camera?" Cost, night performance and privacy. Cameras come as an upgrade.
On market size: estimates vary a lot between research firms (about $28B to $68B for the global e-bike market in 2025). That's why the pitch uses the delivery-segment figure, which is one firm's estimate.`);

  // ===== 15. Thank you =====================================================
  s = pres.addSlide({ masterName: "Full bleed", sectionTitle: "Closing" });
  s.addImage({ path: photo("closing_riders"), x: 0, y: 0, w: W, h: 7.5, sizing: { type: "cover", w: W, h: 7.5 },
    altText: "Two delivery riders on e-bikes in a protected bike lane at golden hour", objectName: "Closing photo" });
  s.addImage({ data: fadeTop, x: 0, y: 0, w: W, h: 7.5, altText: "", objectName: "Shade" });
  text(s, "Thank you", { x: 0.6, y: 0.75, w: 12.13, h: 1.4, fontSize: 80, bold: true, color: LIGHT, fontFace: "Arial",
    align: "center", valign: "middle", objectName: "Thank you" });
  text(s, "RideGuard  ·  Smart safety for the riders who need it most", { x: 0.6, y: 2.2, w: 12.13, h: 0.5, fontSize: 22,
    bold: true, color: AMBER, align: "center", valign: "middle", objectName: "Sign-off" });
  text(s, "Ahmad", { x: 0.6, y: 2.75, w: 12.13, h: 0.4, fontSize: 18, color: LIGHT, align: "center", valign: "middle",
    objectName: "Presenter" });
  s.addNotes("Thank you.");

  await pres.writeFile({ fileName: OUT });
  const { applyTheme } = require(APPLY_THEME);
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
}

build().catch((e) => { console.error(e); process.exit(1); });
