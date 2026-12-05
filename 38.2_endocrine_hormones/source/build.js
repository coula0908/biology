// Chapter 38.2 "How Do Endocrine Hormones Produce Their Effects?" — presentation decks with a Korean
// read-aloud script in the speaker notes: English slides (main) and the same slides in Korean (ko).
// Build (from this folder):  npm install  &&  npm run build
//   → writes ../38.2_Endocrine_Hormones.pptx with its script (_script.docx, _script.md) and ../38.2_Endocrine_Hormones_Korean.pptx
// Helpers and the PowerPoint clean-up step come from the 32.1 Homeostasis deck (../../32.1_homeostasis/source).
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const gi = require("react-icons/gi");
const md = require("react-icons/md");
const tb = require("react-icons/tb");

// Usage: node build.js <main|ko> [out.pptx]
//   main → English slides, plus the read-aloud script as Word and Markdown files
//   ko   → the same slides with Korean slide text (same layout, same speaker notes)
// Every visible slide string is written L(english, korean).
const VARIANT = process.argv[2] || "main";
if (!["main", "ko"].includes(VARIANT)) throw new Error(`unknown variant "${VARIANT}" (use main or ko)`);
const KO = VARIANT === "ko";
const L = (en, ko) => (KO ? ko : en);
const FILE = { main: "38.2_Endocrine_Hormones.pptx", ko: "38.2_Endocrine_Hormones_Korean.pptx" }[VARIANT];
const OUT = path.resolve(process.argv[3] || path.join(__dirname, "..", FILE));
const NOTES = require("./notes.js"); // both decks share the Korean read-aloud script
function NOTE(id) {
  if (!NOTES[id]) throw new Error(`no speaker notes for slide "${id}"`);
  return NOTES[id];
}
let CURRENT_SECTION = null;
const OUTLINE = []; // [{ id, title, kr, section }] for the script export

const HEX = { ink: "1D2733", navy: "12304A", light: "EEF3F6", coral: "E2553B", teal: "167D8C", amber: "F2A541", slate: "5C6B7A", ice: "8ED1DC", green: "3E8E5E", white: "FFFFFF" };
const THEME = {
  name: "Chemical Messengers",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: { dk1: HEX.ink, lt1: HEX.white, dk2: HEX.navy, lt2: HEX.light, accent1: HEX.coral, accent2: HEX.teal, accent3: HEX.amber, accent4: HEX.slate, accent5: HEX.ice, accent6: HEX.green, hlink: HEX.teal, folHlink: HEX.slate },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = L("38.2 How Do Endocrine Hormones Produce Their Effects?", "38.2 내분비호르몬은 어떻게 효과를 발휘하는가?");
pres.subject = L("General Biology — Chapter 38.2", "일반생물학 — 38장 2절");
const C = pres.SchemeColor;
const S = pres.shapes;

const iconCache = new Map();
async function icon(Comp, hex, px = 256) {
  const key = (Comp.name || Math.random()) + hex + px;
  if (iconCache.has(key)) return iconCache.get(key);
  const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: "#" + hex, size: px }));
  const buf = await sharp(Buffer.from(svg)).resize(px, px).png().toBuffer();
  const d = "image/png;base64," + buf.toString("base64");
  iconCache.set(key, d);
  return d;
}

async function photo(file, wIn, hIn, { pos = "centre", radius = 0.14, bg = HEX.white, px = 1200 } = {}) {
  const W = Math.round(px), H = Math.round((px * hIn) / wIn);
  const base = sharp(file).rotate().toColorspace("srgb").resize(W, H, { fit: "cover", position: pos });
  if (radius > 0) {
    const r = Math.round((radius / wIn) * W);
    const mask = Buffer.from(`<svg width="${W}" height="${H}"><rect x="0" y="0" width="${W}" height="${H}" rx="${r}" ry="${r}" fill="#fff"/></svg>`);
    const rounded = await base.composite([{ input: mask, blend: "dest-in" }]).png().toBuffer();
    const out = await sharp(rounded).flatten({ background: "#" + bg }).jpeg({ quality: 85 }).toBuffer();
    return "image/jpeg;base64," + out.toString("base64");
  }
  const out = await base.jpeg({ quality: 85 }).toBuffer();
  return "image/jpeg;base64," + out.toString("base64");
}

async function figure(file) {
  const out = await sharp(file).toColorspace("srgb").jpeg({ quality: 92 }).toBuffer();
  const m = await sharp(out).metadata();
  return { data: "image/jpeg;base64," + out.toString("base64"), ar: m.width / m.height };
}

async function svgPng(svg, px) {
  const buf = await sharp(Buffer.from(svg)).resize(px).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// ---------------------------------------------------------------- helpers
// Rough text width (inches) for Calibri / Malgun Gothic, used to size chips and tags.
// Hangul counts a full em so Korean chips and tags never wrap.
function tw(str, pt, bold = false) {
  let em = 0;
  for (const ch of str) {
    const c = ch.codePointAt(0);
    if ((c >= 0xac00 && c <= 0xd7a3) || (c >= 0x3130 && c <= 0x318f)) em += 1.0;
    else if (/[A-Z]/.test(ch)) em += 0.6;
    else if (/[a-z]/.test(ch)) em += 0.48;
    else if (/[0-9]/.test(ch)) em += 0.51;
    else if (ch === " ") em += 0.23;
    else em += 0.36;
  }
  return ((em * pt) / 72) * (bold ? 1.07 : 1);
}

const TXT = { valign: "top", margin: 0, isTextBox: true, color: C.text1, fontSize: 16 };
const HANGUL = /[\uac00-\ud7a3]/;
function text(s, runs, x, y, w, h, o = {}) {
  if (KO) {
    // Malgun Gothic has no italic, and slanted Hangul reads poorly: Korean text is set upright.
    const all = typeof runs === "string" ? runs : runs.map((q) => q.text).join("");
    if (o.italic && HANGUL.test(all)) o = Object.assign({}, o, { italic: false });
    if (typeof runs !== "string") runs = runs.map((q) => (q.options && q.options.italic && HANGUL.test(q.text) ? { text: q.text, options: Object.assign({}, q.options, { italic: false }) } : q));
  }
  s.addText(runs, Object.assign({ x, y, w, h }, TXT, o));
}
// bullets: items are strings or arrays of {text, options}
function bl(items, { gap = 6, indent = 14, size } = {}) {
  const out = [];
  items.forEach((it, i) => {
    const runs = typeof it === "string" ? [{ text: it }] : it;
    runs.forEach((r, j) => {
      const o = Object.assign({}, r.options || {});
      if (size) o.fontSize = o.fontSize || size;
      if (j === 0) { o.bullet = { indent }; o.paraSpaceAfter = gap; }
      if (j === runs.length - 1 && i < items.length - 1) o.breakLine = true;
      out.push({ text: r.text, options: o });
    });
  });
  return out;
}
const b = (t, o = {}) => ({ text: t, options: Object.assign({ bold: true }, o) });
const t = (t, o = {}) => ({ text: t, options: o });

function card(s, x, y, w, h, { fill = C.background2, line, r = 0.12, transparency, shadow = false, name } = {}) {
  const o = { x, y, w, h, rectRadius: r, fill: { color: fill }, line: line ? { color: line, width: 1.25 } : { type: "none" } };
  if (transparency !== undefined) o.fill.transparency = transparency;
  if (shadow) o.shadow = { type: "outer", color: "000000", opacity: 0.14, blur: 8, offset: 2, angle: 90 };
  if (name) o.objectName = name;
  s.addShape(S.ROUNDED_RECTANGLE, o);
}

function chip(s, x, y, en, kr, { col = C.accent2, size = 14, h = 0.38, fillT = 87, enCol, w } = {}) {
  const width = w || tw(en, size, true) + (kr ? tw("  " + kr, size) : 0) + 0.34;
  const runs = [{ text: en, options: { bold: true, color: enCol || col } }];
  if (kr) runs.push({ text: "  " + kr, options: { color: C.text1 } });
  s.addText(runs, { shape: S.ROUNDED_RECTANGLE, x, y, w: width, h, rectRadius: h / 2, fill: { color: col, transparency: fillT }, line: { color: col, width: 1 }, fontSize: size, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "term chip: " + en });
  return width;
}

function tag(s, label, { col = C.text2, txt = C.background1 } = {}) {
  const w = tw(label, 12, true) * 1.12 + 0.44;
  s.addText(label, { shape: S.ROUNDED_RECTANGLE, x: 0.6, y: 0.28, w, h: 0.32, rectRadius: 0.16, fill: { color: col }, line: { type: "none" }, fontSize: 12, bold: true, color: txt, charSpacing: 1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "section tag" });
}

async function iconCircle(s, x, y, d, Comp, { bg = C.accent2, fg = HEX.white, scale = 0.56, name } = {}) {
  s.addShape(S.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { type: "none" }, objectName: name ? name + " circle" : undefined });
  const iw = d * scale;
  s.addImage({ data: await icon(Comp, fg), x: x + (d - iw) / 2, y: y + (d - iw) / 2, w: iw, h: iw, altText: name || "icon" });
}
async function ic(s, Comp, hex, x, y, d, alt) {
  s.addImage({ data: await icon(Comp, hex), x, y, w: d, h: d, altText: alt || "icon" });
}

function arrow(s, x1, y1, x2, y2, { col = C.accent4, w = 2.25, head = "triangle", dash, name } = {}) {
  const ln = { color: col, width: w };
  if (head) ln.endArrowType = head;
  if (dash) ln.dashType = dash;
  s.addShape(S.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipH: x2 < x1, flipV: y2 < y1, line: ln, objectName: name });
}
// polyline through points; arrowhead on the last segment only
function polyline(s, pts, o = {}) {
  for (let i = 1; i < pts.length; i++) arrow(s, pts[i - 1][0], pts[i - 1][1], pts[i][0], pts[i][1], Object.assign({}, o, { head: i === pts.length - 1 ? (o.head === undefined ? "triangle" : o.head) : null }));
}

// smooth curve through points (inches, relative to box origin) using horizontal-tangent cubics
function curve(s, x, y, w, h, pts, line) {
  const P2 = [{ x: pts[0][0], y: pts[0][1] }];
  for (let i = 1; i < pts.length; i++) {
    const [x0, y0] = pts[i - 1], [x1, y1] = pts[i], dx = x1 - x0;
    P2.push({ x: x1, y: y1, curve: { type: "cubic", x1: x0 + dx / 2, y1: y0, x2: x1 - dx / 2, y2: y1 } });
  }
  s.addShape(S.CUSTOM_GEOMETRY, { x, y, w, h, points: P2, line });
}

function credit(s, str, x, y, w, { col = C.accent4, align = "left" } = {}) {
  text(s, str, x, y, w, 0.24, { fontSize: 10, color: col, italic: true, align, objectName: "image credit" });
}

// kr: Korean subtitle. It is not drawn on the slide (English-only slides, larger text);
// it heads the slide's part of the Word/Markdown script.
function contentSlide(_section, tagLabel, tagOpts, title, kr, master = "CONTENT") {
  const s = pres.addSlide({ masterName: master, sectionTitle: CURRENT_SECTION });
  OUTLINE.push({ title, kr });
  if (tagLabel) tag(s, tagLabel, tagOpts);
  s.addText(title, { placeholder: "title" });
  return s;
}

// ---------------------------------------------------------------- drawings
// Diagrams are SVG art (no text) placed as one picture; every label and step number on top of them is a
// PowerPoint text box, so the wording can be edited and the Korean deck gets Korean labels.
// SVG units are 1/100 inch, so a point (X, Y) in the art sits at (box.x + X/100, box.y + Y/100) on the slide.
function svgDoc(wIn, hIn, inner) {
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${Math.round(wIn * 100)} ${Math.round(hIn * 100)}" width="${Math.round(wIn * 100)}" height="${Math.round(hIn * 100)}">${inner}</svg>`;
}
async function art(s, svg, x, y, w, h, alt) {
  s.addImage({ data: await svgPng(svg, Math.round(w * 220)), x, y, w, h, altText: alt });
}
function hexPts(cx, cy, r) {
  const p = [];
  for (let i = 0; i < 6; i++) { const a = (Math.PI / 3) * i + Math.PI / 6; p.push(`${(cx + r * Math.cos(a)).toFixed(1)},${(cy + r * Math.sin(a)).toFixed(1)}`); }
  return p.join(" ");
}
// steroid: three fused six-membered rings and a five-membered ring (the cholesterol-like skeleton)
function steroidSvg(cx, cy, r, fill = "#" + HEX.amber, stroke = "#C47F17") {
  const h = r * Math.sqrt(3) / 2;
  const centers = [[cx - 2 * h, cy + r * 0.75], [cx, cy + r * 0.75], [cx + h, cy - r * 0.75]];
  let out = centers.map(([x, y]) => `<polygon points="${hexPts(x, y, r)}" fill="${fill}" stroke="${stroke}" stroke-width="${Math.max(1.5, r * 0.14)}" stroke-linejoin="round"/>`).join("");
  // five-membered ring fused to the right of the third ring
  const px = cx + 2 * h + r * 0.62, py = cy - r * 0.75;
  const pent = [];
  for (let i = 0; i < 5; i++) { const a = (2 * Math.PI / 5) * i + Math.PI; pent.push(`${(px + r * 0.85 * Math.cos(a)).toFixed(1)},${(py + r * 0.85 * Math.sin(a)).toFixed(1)}`); }
  out += `<polygon points="${pent.join(" ")}" fill="${fill}" stroke="${stroke}" stroke-width="${Math.max(1.5, r * 0.14)}" stroke-linejoin="round"/>`;
  return out;
}
// peptide: a chain of amino-acid beads
function beads(pts, r, fill, stroke) {
  let out = `<polyline points="${pts.map((p) => p.join(",")).join(" ")}" fill="none" stroke="${stroke}" stroke-width="${r * 0.5}" stroke-linejoin="round"/>`;
  for (const [x, y] of pts) out += `<circle cx="${x}" cy="${y}" r="${r}" fill="${fill}" stroke="${stroke}" stroke-width="${r * 0.22}"/>`;
  return out;
}
function arrowDefs(id, col) {
  return `<defs><marker id="${id}" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 z" fill="${col}"/></marker></defs>`;
}
// vertical lipid bilayer from y0 to y1, centred on x
function membraneV(x, y0, y1) {
  let out = `<rect x="${x - 16}" y="${y0}" width="32" height="${y1 - y0}" fill="#F7E6C4"/>`;
  for (let y = y0 + 6; y < y1; y += 12) {
    out += `<line x1="${x - 10}" y1="${y}" x2="${x - 2}" y2="${y}" stroke="#E2C48E" stroke-width="2"/><line x1="${x + 2}" y1="${y}" x2="${x + 10}" y2="${y}" stroke="#E2C48E" stroke-width="2"/>`;
    out += `<circle cx="${x - 13}" cy="${y}" r="5.2" fill="#E7A94C"/><circle cx="${x + 13}" cy="${y}" r="5.2" fill="#E7A94C"/>`;
  }
  return out;
}
function dna(x0, x1, y, amp = 13) {
  const N = 60, a = [], b = [];
  for (let i = 0; i <= N; i++) {
    const x = x0 + ((x1 - x0) * i) / N, ph = (i / N) * Math.PI * 2 * ((x1 - x0) / 95);
    a.push(`${x.toFixed(1)},${(y + amp * Math.sin(ph)).toFixed(1)}`);
    b.push(`${x.toFixed(1)},${(y - amp * Math.sin(ph)).toFixed(1)}`);
  }
  let rungs = "";
  for (let x = x0 + 8; x < x1; x += 12) {
    const ph = ((x - x0) / (x1 - x0)) * Math.PI * 2 * ((x1 - x0) / 95);
    const dy = amp * Math.sin(ph);
    rungs += `<line x1="${x}" y1="${y + dy}" x2="${x}" y2="${y - dy}" stroke="#9FB7CC" stroke-width="2"/>`;
  }
  return rungs + `<polyline points="${a.join(" ")}" fill="none" stroke="#${HEX.navy}" stroke-width="4"/><polyline points="${b.join(" ")}" fill="none" stroke="#${HEX.teal}" stroke-width="4"/>`;
}

// Fig. 38-2 redrawn (box 7.7 x 5.3 in): steroid hormone action on a target cell
const FIG382 = (() => {
  const A = "#" + HEX.slate;
  let g = arrowDefs("a", A);
  g += `<rect x="176" y="0" width="594" height="530" fill="#EAF3F7"/>`;
  g += membraneV(160, 0, 530);
  g += `<rect x="455" y="40" width="305" height="460" rx="95" fill="#D3E3F1" stroke="#5C7A99" stroke-width="4"/>`;
  g += `<rect x="465" y="50" width="285" height="440" rx="86" fill="none" stroke="#5C7A99" stroke-width="2" stroke-dasharray="40 9"/>`;
  g += steroidSvg(62, 120, 15);
  g += `<path d="M112 118 L230 118" stroke="${A}" stroke-width="3" stroke-dasharray="7 6" fill="none" marker-end="url(#a)"/>`;
  g += steroidSvg(270, 120, 15);
  g += `<path d="M322 128 C390 140 430 150 492 162" stroke="${A}" stroke-width="3" stroke-dasharray="7 6" fill="none" marker-end="url(#a)"/>`;
  // hormone + receptor in the nucleus
  g += `<circle cx="560" cy="172" r="36" fill="#${HEX.coral}"/>`;
  g += steroidSvg(522, 150, 11);
  g += `<path d="M560 214 L560 262" stroke="${A}" stroke-width="3" fill="none" marker-end="url(#a)"/>`;
  // DNA with the complex and RNA polymerase on it
  g += dna(475, 745, 330);
  g += `<circle cx="548" cy="302" r="30" fill="#${HEX.coral}"/>`;
  g += steroidSvg(514, 282, 9);
  g += `<circle cx="650" cy="330" r="27" fill="#${HEX.teal}" stroke="#0F5C67" stroke-width="3"/>`;
  // mRNA leaving through a nuclear pore to the ribosome
  g += `<path d="M650 358 C640 430 600 452 520 452 C470 452 440 440 375 430" stroke="#C0392B" stroke-width="5" fill="none"/>`;
  g += `<ellipse cx="345" cy="408" rx="40" ry="26" fill="#8C6BB1"/><ellipse cx="345" cy="440" rx="32" ry="17" fill="#B79BD6"/>`;
  g += beads([[318, 388], [298, 372], [276, 380], [256, 396], [236, 384], [214, 392]], 9, "#" + HEX.green, "#2C6A45");
  return g;
})();

// Fig. 38-3 redrawn (box 7.7 x 5.3 in): peptide / amino acid derived hormone acting through a second messenger
const FIG383 = (() => {
  const A = "#" + HEX.slate;
  let g = arrowDefs("a", A);
  g += `<rect x="176" y="0" width="594" height="530" fill="#EAF3F7"/>`;
  g += membraneV(160, 0, 530);
  // nucleus corner
  g += `<ellipse cx="770" cy="560" rx="200" ry="135" fill="#D3E3F1" stroke="#5C7A99" stroke-width="4"/>`;
  g += dna(610, 770, 500, 9);
  // receptor spanning the membrane, hormone docked in its outer cup
  g += `<path d="M128 150 L128 270 Q128 285 143 285 L180 285 Q195 285 195 270 L195 150 Q195 135 180 135 L172 135 L172 175 Q161 190 150 175 L150 135 L143 135 Q128 135 128 150 Z" fill="#${HEX.coral}"/>`;
  g += beads([[62, 104], [84, 118], [106, 132], [128, 146], [146, 160], [161, 172]], 9, "#" + HEX.teal, "#0F5C67");
  // cAMP-synthesizing enzyme beside the receptor, inside face of the membrane
  g += `<path d="M178 300 Q178 290 190 290 L240 290 Q262 290 262 318 Q262 346 240 346 L190 346 Q178 346 178 336 Z" fill="#E8833A"/>`;
  g += `<path d="M188 280 L196 292" stroke="${A}" stroke-width="3" fill="none"/>`;
  // ATP -> cyclic AMP
  g += `<rect x="300" y="196" width="76" height="40" rx="20" fill="#F7D774" stroke="#C9A227" stroke-width="2"/>`;
  g += `<path d="M300 232 C255 250 255 285 262 300" stroke="${A}" stroke-width="3" fill="none" marker-end="url(#a)"/>`;
  g += `<path d="M262 346 C262 380 290 400 318 404" stroke="${A}" stroke-width="3" fill="none" marker-end="url(#a)"/>`;
  g += `<polygon points="${[0, 1, 2, 3, 4].map((i) => { const a = (2 * Math.PI / 5) * i - Math.PI / 2; return `${(345 + 22 * Math.cos(a)).toFixed(1)},${(410 + 22 * Math.sin(a)).toFixed(1)}`; }).join(" ")}" fill="#7BC47F" stroke="#3E8E5E" stroke-width="3"/>`;
  // cAMP activates an inactive enzyme
  g += `<path d="M372 410 L440 410" stroke="${A}" stroke-width="3" fill="none" marker-end="url(#a)"/>`;
  g += `<path d="M450 392 a26 26 0 1 0 52 0 l-12 0 a14 14 0 0 1 -28 0 z" fill="#9AA6B2" transform="translate(0,30)"/>`;
  g += `<path d="M476 390 L476 300" stroke="${A}" stroke-width="3" fill="none" marker-end="url(#a)"/>`;
  g += `<path d="M450 262 a26 26 0 1 0 52 0 l-12 0 a14 14 0 0 1 -28 0 z" fill="#E2553B" transform="translate(0,0)"/>`;
  // the active enzyme turns a reactant into a product
  g += `<rect x="560" y="300" width="18" height="60" rx="9" fill="#4A78C2" transform="rotate(25 569 330)"/>`;
  g += `<path d="M560 300 C540 270 520 262 508 262" stroke="${A}" stroke-width="3" fill="none" marker-end="url(#a)"/>`;
  g += `<path d="M508 248 C540 200 600 180 640 182" stroke="${A}" stroke-width="3" fill="none" marker-end="url(#a)"/>`;
  g += beads([[662, 186], [686, 172], [706, 186]], 11, "#" + HEX.green, "#2C6A45");
  return g;
})();

// title motif: a target cell with surface receptors, a nucleus and hormones arriving
const TITLE_CELL = (() => {
  let g = arrowDefs("a", "#" + HEX.ice);
  g += `<circle cx="200" cy="200" r="150" fill="#1C4466" stroke="#${HEX.ice}" stroke-width="14"/>`;
  g += `<circle cx="215" cy="215" r="58" fill="#2A5A80" stroke="#${HEX.ice}" stroke-width="5" stroke-dasharray="26 7"/>`;
  g += dna(178, 252, 215, 8).replace(/#12304A/g, "#" + HEX.ice);
  for (const ang of [-120, -60, 15, 75, 165]) {
    const a = (ang * Math.PI) / 180, x = 200 + 150 * Math.cos(a), y = 200 + 150 * Math.sin(a);
    g += `<circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="15" fill="#${HEX.coral}"/>`;
  }
  const a0 = (-60 * Math.PI) / 180;
  g += beads([[200 + 185 * Math.cos(a0) + 10, 200 + 185 * Math.sin(a0) - 8], [200 + 172 * Math.cos(a0), 200 + 172 * Math.sin(a0)], [200 + 190 * Math.cos(a0) - 12, 200 + 190 * Math.sin(a0) - 14]], 8, "#" + HEX.teal, "#B9E6EC");
  g += steroidSvg(40, 70, 11);
  g += `<path d="M86 88 L146 128" stroke="#${HEX.ice}" stroke-width="3" stroke-dasharray="6 5" marker-end="url(#a)"/>`;
  g += steroidSvg(150, 158, 9);
  return g;
})();

// ---------------------------------------------------------------- layouts
const FOOT = L("38.2 Endocrine Hormones · 내분비호르몬", "38.2 내분비호르몬 · Endocrine Hormones");
const footer = { text: { text: FOOT, options: { x: 0.6, y: 7.02, w: 5, h: 0.28, fontSize: 10, color: C.accent4, margin: 0, valign: "middle" } } };
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.75, y: 2.35, w: 7.6, h: 2.3, fontSize: 40, bold: true, color: C.background1, align: "left", valign: "top", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "kr", type: "body", x: 0.75, y: 4.8, w: 7.6, h: 0.9, fontSize: 22, color: C.accent5, align: "left", valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: HEX.white },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.66, w: 12.13, h: 0.64, fontSize: 34, bold: true, color: C.text2, align: "left", valign: "middle", margin: 0 }, text: "" } },
    footer,
  ],
  slideNumber: { x: 12.23, y: 7.02, w: 0.5, h: 0.28, fontSize: 10, color: HEX.slate, align: "right" },
});

const T_CASE = { col: C.accent3, txt: C.text1 };
const T_PART = { col: C.text2, txt: C.background1 };
const T_QUIZ = { col: C.accent1, txt: C.background1 };
const T_REV = { col: C.accent4, txt: C.background1 };
const COL = { steroid: C.accent3, peptide: C.accent2, amino: C.accent6 };

function numBadge(s, n, x, y, d = 0.42, col = C.text2, size = 16) {
  s.addText(String(n), { shape: S.OVAL, x, y, w: d, h: d, fill: { color: col }, line: { color: HEX.white, width: 1.5 }, fontSize: size, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "step " + n });
}
// label on a diagram, given in diagram units (1/100 in) relative to the diagram box
function lab(s, box, str, X, Y, W, o = {}) {
  text(s, str, box.x + X / 100, box.y + Y / 100, W / 100, o.h || 0.3, Object.assign({ fontSize: 14, color: C.text1 }, o));
}
// numbered step list in a column
function steps(s, items, x, y, w, rowH, { col = C.text2, size = 17 } = {}) {
  items.forEach((it, i) => {
    numBadge(s, i + 1, x, y + i * rowH + 0.06, 0.42, col);
    text(s, it, x + 0.56, y + i * rowH, w - 0.56, rowH - 0.05, { fontSize: size });
  });
}

// ================================================================ slides
const SL = {};

SL.title = async () => {
  const s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: CURRENT_SECTION });
  OUTLINE.push({ title: "How Do Endocrine Hormones Produce Their Effects?", kr: "내분비호르몬은 어떻게 효과를 발휘하는가?" });
  text(s, "38.2", 0.75, 1.0, 3, 0.6, { fontSize: 30, bold: true, color: C.accent1 });
  text(s, L("GENERAL BIOLOGY  ·  CHAPTER 38  ·  HORMONES", "일반생물학  ·  38장  ·  호르몬"), 0.75, 1.55, 7.5, 0.35, { fontSize: 14, bold: true, color: C.accent3, charSpacing: 2 });
  if (KO) {
    s.addText([{ text: "내분비호르몬은 어떻게" }, { text: "효과를 발휘하는가?", options: { softBreakBefore: true } }], { placeholder: "title" });
    s.addText("How Do Endocrine Hormones Produce Their Effects?", { placeholder: "kr" });
  } else {
    s.addText("How Do Endocrine Hormones Produce Their Effects?", { placeholder: "title" });
    s.addText("내분비호르몬은 어떻게 효과를 발휘하는가?", { placeholder: "kr" });
  }
  await art(s, svgDoc(4, 4, TITLE_CELL), 8.75, 1.75, 4, 4, "A target cell with surface receptors, a nucleus, and hormones arriving");
  text(s, L("target cell", "표적세포"), 9.45, 6.0, 2.6, 0.4, { fontSize: 16, italic: true, color: C.accent5, align: "center" });
  s.addNotes(NOTE("title"));
};

SL.roadmap = async () => {
  const s = contentSlide(null, L("OVERVIEW", "개요"), T_REV, L("Today’s Questions", "오늘의 질문"), "오늘의 질문 — 교재의 학습 목표(Check Your Learning) 세 가지");
  const items = [
    { n: "1", q: L("What are the three classes of endocrine hormones?", "내분비호르몬의 세 가지 종류는?"), I: fa.FaFlask, col: C.accent3 },
    { n: "2", q: L("How do hormones affect their target cells?", "호르몬은 표적세포에 어떻게 작용할까?"), I: fa.FaKey, col: C.accent2 },
    { n: "3", q: L("How do negative and positive feedback regulate hormone release?", "음성피드백과 양성피드백은 호르몬 분비를 어떻게 조절할까?"), I: fa.FaSyncAlt, col: C.accent1 },
  ];
  const w = 3.88, gap = 0.245;
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * (w + gap), it = items[i];
    card(s, x, 1.55, w, 3.95, { fill: C.background2, r: 0.16 });
    await iconCircle(s, x + 0.3, 1.85, 0.95, it.I, { bg: it.col, name: "question " + it.n });
    text(s, L("QUESTION ", "질문 ") + it.n, x + 1.4, 1.85, 2.3, 0.95, { fontSize: 20, bold: true, color: it.col, valign: "middle" });
    text(s, it.q, x + 0.3, 3.05, w - 0.55, 2.3, { fontSize: 24, bold: true });
  }
  card(s, 0.6, 5.75, 12.13, 1.1, { fill: C.accent3, transparency: 80, r: 0.2 });
  await ic(s, fa.FaSyringe, HEX.ink, 0.95, 6.03, 0.55, "insulin");
  text(s, L([b("Case Study: "), t("insulin resistance — how insulin acts on its target cells, and what keeps it in check")], [b("Case Study: "), t("인슐린 저항성 — 인슐린은 표적세포에 어떻게 작용하고, 무엇이 그 작용을 억제할까")]), 1.75, 5.75, 6.6, 1.1, { fontSize: 18, valign: "middle" });
  await ic(s, fa.FaQuestionCircle, HEX.coral, 8.75, 6.03, 0.55, "quiz");
  text(s, L([b("Quiz: "), t("two questions at the end")], [b("퀴즈: "), t("마지막에 두 문제")]), 9.45, 5.75, 3.1, 1.1, { fontSize: 18, valign: "middle" });
  s.addNotes(NOTE("roadmap"));
};

SL.classes = async () => {
  const s = contentSlide(null, L("PART 1 · THREE CLASSES", "PART 1 · 세 종류"), T_PART, L("Three Classes of Vertebrate Endocrine Hormones", "척추동물 내분비호르몬의 세 종류"), "척추동물 내분비호르몬의 세 종류");
  const cols = [
    {
      name: L("Steroid hormones", "스테로이드 호르몬"), col: COL.steroid, hex: HEX.amber,
      made: L([t("Synthesized from "), b("cholesterol")], [b("콜레스테롤"), t("로부터 합성")]),
      sol: L("Lipid-soluble", "지용성"), solCol: C.accent3,
      ex: L("testosterone, estrogen, cortisol, aldosterone", "테스토스테론, 에스트로겐, 코르티솔, 알도스테론"),
      rec: L("Receptor: inside the cell", "수용체: 세포 안"),
      svg: steroidSvg(118, 58, 26),
    },
    {
      name: L("Peptide hormones", "펩타이드 호르몬"), col: COL.peptide, hex: HEX.teal,
      made: L([b("Chains of amino acids")], [b("아미노산 사슬")]),
      sol: L("Water-soluble", "수용성"), solCol: C.accent2,
      ex: L("insulin, glucagon, ADH, oxytocin, growth hormone", "인슐린, 글루카곤, 항이뇨호르몬(ADH), 옥시토신, 생장호르몬"),
      rec: L("Receptor: on the cell surface", "수용체: 세포 표면"),
      svg: beads([[40, 70], [72, 48], [104, 70], [136, 48], [168, 70], [200, 48], [232, 70]], 15, "#" + HEX.teal, "#0F5C67"),
    },
    {
      name: L("Amino acid derived hormones", "아미노산 유도체 호르몬"), col: COL.amino, hex: HEX.green,
      made: L([b("One or two modified amino acids")], [b("변형된 아미노산 한두 개"), t("로 구성")]),
      sol: L("Mostly water-soluble", "대부분 수용성"), solCol: C.accent6,
      ex: L("epinephrine (adrenaline), norepinephrine, thyroxine, melatonin", "에피네프린(아드레날린), 노르에피네프린, 티록신, 멜라토닌"),
      rec: L("Receptor: on the cell surface (thyroxine: inside)", "수용체: 세포 표면 (티록신은 세포 안)"),
      svg: beads([[100, 60], [140, 60]], 17, "#" + HEX.green, "#2C6A45") + `<rect x="160" y="30" width="22" height="22" rx="4" fill="#${HEX.amber}" stroke="#C47F17" stroke-width="3"/><rect x="66" y="66" width="22" height="22" rx="4" fill="#${HEX.amber}" stroke="#C47F17" stroke-width="3"/>`,
    },
  ];
  const w = 3.88, gap = 0.245;
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * (w + gap), c = cols[i];
    card(s, x, 1.55, w, 5.3, { fill: C.background2, r: 0.16 });
    s.addShape(S.RECTANGLE, { x, y: 1.55, w, h: 0.12, fill: { color: c.col }, line: { type: "none" } });
    text(s, c.name, x + 0.25, 1.8, w - 0.5, 0.5, { fontSize: 22, bold: true, color: c.col, valign: "middle" });
    await art(s, svgDoc(2.7, 1.2, c.svg), x + (w - 2.7) / 2, 2.4, 2.7, 1.2, c.name + " structure sketch");
    text(s, c.made, x + 0.25, 3.7, w - 0.5, 0.75, { fontSize: 20 });
    chip(s, x + 0.25, 4.45, c.sol, null, { col: c.solCol, size: 16, h: 0.42, enCol: C.text1 });
    text(s, [b(L("e.g. ", "예: "), { color: C.accent4 }), t(c.ex)], x + 0.25, 5.05, w - 0.5, 0.95, { fontSize: 17 });
    text(s, c.rec, x + 0.25, 6.1, w - 0.5, 0.6, { fontSize: 16, bold: true, color: C.text2, valign: "middle" });
  }
  s.addNotes(NOTE("classes"));
};

SL.effects = async () => {
  const s = contentSlide(null, L("PART 1 · THREE CLASSES", "PART 1 · 세 종류"), T_PART, L("Receptor Binding Produces One or Both of Two Effects", "수용체 결합이 일으키는 두 가지 효과"), "호르몬이 수용체에 결합하면 두 가지 효과 중 하나 또는 둘 다가 나타난다");
  card(s, 0.6, 1.55, 4.2, 5.3, { fill: C.text2, r: 0.16 });
  await iconCircle(s, 0.95, 1.9, 1.0, fa.FaKey, { bg: C.accent3, fg: HEX.ink, name: "hormone" });
  await iconCircle(s, 2.15, 1.9, 1.0, fa.FaLock, { bg: C.accent1, name: "receptor" });
  text(s, L([b("Hormone + receptor", { color: C.accent5, breakLine: true }), t("Hormones bind to receptors located ", { color: C.background1 }), b("on the surface of", { color: C.accent3 }), t(", or ", { color: C.background1 }), b("inside", { color: C.accent3 }), t(", a target cell.", { color: C.background1 })], [b("호르몬 + 수용체", { color: C.accent5, breakLine: true }), t("호르몬은 표적세포의 ", { color: C.background1 }), b("표면", { color: C.accent3 }), t(" 또는 ", { color: C.background1 }), b("내부", { color: C.accent3 }), t("에 있는 수용체에 결합한다.", { color: C.background1 })]), 0.95, 3.15, 3.55, 2.3, { fontSize: 20 });
  text(s, L("Only cells with the right receptor respond.", "맞는 수용체가 있는 세포만 반응한다."), 0.95, 5.65, 3.55, 1.0, { fontSize: 17, italic: true, color: C.accent5 });
  arrow(s, 4.85, 3.4, 5.55, 2.75, { col: C.accent4, w: 3 });
  arrow(s, 4.85, 5.0, 5.55, 5.65, { col: C.accent4, w: 3 });
  const rows = [
    { y: 1.55, I: fa.FaDna, col: C.accent2, h: L("① Regulate gene transcription", "① 유전자 전사 조절"), d: L("→ changes the amounts or types of proteins the cell synthesizes", "→ 세포가 합성하는 단백질의 양이나 종류가 바뀐다") },
    { y: 4.3, I: fa.FaCogs, col: C.accent1, h: L("② Change the cell’s metabolism", "② 세포의 물질대사 변화"), d: L("→ usually by activating or inhibiting enzymes", "→ 주로 효소를 활성화하거나 억제해서") },
  ];
  for (const r of rows) {
    card(s, 5.65, r.y, 7.08, 2.55, { fill: C.background2, r: 0.16 });
    await iconCircle(s, 5.95, r.y + 0.75, 1.05, r.I, { bg: r.col, name: r.h });
    text(s, [b(r.h, { color: r.col, fontSize: 24, breakLine: true }), t(r.d, { fontSize: 20 })], 7.3, r.y + 0.2, 5.2, 2.15, { valign: "middle" });
  }
  s.addNotes(NOTE("effects"));
};

SL.steroid = async () => {
  const s = contentSlide(null, L("PART 2 · STEROID HORMONES", "PART 2 · 스테로이드 호르몬"), T_PART, L("Steroid Hormones Bind to Receptors Inside Target Cells", "스테로이드 호르몬은 표적세포 안의 수용체에 결합한다"), "스테로이드 호르몬은 대개 표적세포 안의 수용체에 결합한다 (교재 그림 38-2 재구성)");
  const box = { x: 0.6, y: 1.55, w: 7.7, h: 5.3 };
  await art(s, svgDoc(box.w, box.h, FIG382), box.x, box.y, box.w, box.h, "Redrawn Figure 38-2: a steroid hormone enters a target cell, binds a receptor, and changes gene transcription");
  lab(s, box, L("interstitial fluid", "세포간질액"), 4, 8, 140, { italic: true, color: C.accent4 });
  lab(s, box, L("steroid hormone", "스테로이드 호르몬"), 4, 150, 140, { bold: true, color: "B7791F", h: 0.55 });
  lab(s, box, L("plasma\nmembrane", "세포막"), 4, 470, 132, { color: C.accent4, align: "right", h: 0.55 });
  lab(s, box, L("cytoplasm", "세포질"), 190, 8, 160, { italic: true, color: C.accent4 });
  lab(s, box, L("nucleus", "핵"), 560, 62, 150, { italic: true, color: "3F5F7F" });
  lab(s, box, L("receptor", "수용체"), 602, 160, 140, { bold: true, color: C.accent1 });
  lab(s, box, "DNA", 700, 280, 60, { bold: true, color: C.text2 });
  lab(s, box, L("RNA\npolymerase", "RNA\n중합효소"), 668, 362, 104, { color: C.accent2, bold: true, h: 0.55, fontSize: 13 });
  lab(s, box, "mRNA", 520, 462, 80, { bold: true, color: "C0392B" });
  lab(s, box, L("ribosome", "리보솜"), 300, 458, 120, { color: "6C4F94", bold: true });
  lab(s, box, L("new protein", "새 단백질"), 190, 320, 140, { color: C.accent6, bold: true });
  const B = [[110, 62], [470, 120], [470, 255], [700, 432], [390, 352]];
  B.forEach(([X, Y], i) => numBadge(s, i + 1, box.x + X / 100, box.y + Y / 100, 0.4, C.accent3, 15));
  const x0 = 8.6, w0 = 12.73 - x0;
  steps(s, L([
    [t("Being "), b("lipid-soluble"), t(", the hormone diffuses through the plasma membrane.")],
    [t("It binds a "), b("receptor"), t(" in the cytoplasm or nucleus → "), b("hormone–receptor complex"), t(".")],
    [t("The complex binds to "), b("specific genes"), t(".")],
    [t("It stimulates "), b("transcription"), t(" of messenger RNA (mRNA).")],
    [t("mRNA moves to the cytoplasm and directs "), b("protein synthesis"), t(".")],
  ], [
    [b("지용성"), t("이므로 세포막을 통과해 확산한다.")],
    [t("세포질이나 핵 안의 "), b("수용체"), t("와 결합해 "), b("호르몬-수용체 복합체"), t("를 만든다.")],
    [t("복합체가 "), b("특정 유전자"), t("에 결합한다.")],
    [t("mRNA의 "), b("전사"), t("를 촉진한다.")],
    [t("mRNA가 세포질로 나가 "), b("단백질 합성"), t("을 지시한다.")],
  ]), x0, 1.55, w0, 1.06, { col: C.accent3, size: 18 });
  s.addNotes(NOTE("steroid"));
};

SL.steroidEx = async () => {
  const s = contentSlide(null, L("PART 2 · STEROID HORMONES", "PART 2 · 스테로이드 호르몬"), T_PART, L("Every Cell Is Reached, but Only Target Cells Respond", "모든 세포에 닿지만, 표적세포만 반응한다"), "스테로이드는 모든 세포로 들어가지만 수용체가 있는 세포만 반응한다 — 테스토스테론과 티록신");
  card(s, 0.6, 1.55, 12.13, 1.3, { fill: C.text2, r: 0.16 });
  await ic(s, fa.FaKey, HEX.amber, 0.95, 1.85, 0.7, "key");
  text(s, L([t("Steroid hormones diffuse into ", { color: C.background1 }), b("every cell", { color: C.accent3 }), t(" they encounter, but only cells with ", { color: C.background1 }), b("appropriate receptors", { color: C.accent3 }), t(" can respond.", { color: C.background1 })], [t("스테로이드 호르몬은 만나는 ", { color: C.background1 }), b("모든 세포", { color: C.accent3 }), t("로 확산해 들어가지만, ", { color: C.background1 }), b("알맞은 수용체", { color: C.accent3 }), t("가 있는 세포만 반응할 수 있다.", { color: C.background1 })]), 1.9, 1.55, 10.6, 1.3, { fontSize: 22, valign: "middle" });
  // testosterone
  card(s, 0.6, 3.1, 6.0, 3.75, { fill: C.accent3, transparency: 84, r: 0.16 });
  text(s, L("Example: testosterone (a steroid)", "예: 테스토스테론 (스테로이드)"), 0.9, 3.25, 5.5, 0.5, { fontSize: 22, bold: true, color: "9A5B00" });
  text(s, L("increases the synthesis of proteins involved in the development of …", "다음의 발달에 관여하는 단백질의 합성을 늘린다 …"), 0.9, 3.8, 5.5, 0.75, { fontSize: 18 });
  const parts = [[gi.GiMuscleUp, L("muscles", "근육")], [gi.GiBeard, L("beard", "턱수염")], [fa.FaMale, L("testes, pubic hair,\nand more", "정소, 음모 등")]];
  for (let i = 0; i < 3; i++) {
    const x = 0.95 + i * 1.85;
    await iconCircle(s, x + 0.35, 4.7, 0.95, parts[i][0], { bg: C.accent3, fg: HEX.ink, name: "testosterone target" });
    text(s, parts[i][1], x - 0.1, 5.75, 1.85, 0.9, { fontSize: 17, bold: true, align: "center" });
  }
  // thyroxine
  card(s, 6.85, 3.1, 5.88, 3.75, { fill: C.accent6, transparency: 86, r: 0.16 });
  text(s, L("Thyroxine: acts like a steroid", "티록신: 스테로이드처럼 작용한다"), 7.15, 3.25, 5.4, 0.5, { fontSize: 22, bold: true, color: C.accent6 });
  text(s, L("an amino acid derived hormone, not a steroid — but with a similar mechanism of action", "스테로이드가 아닌 아미노산 유도체 호르몬이지만 작용 방식이 비슷하다"), 7.15, 3.8, 5.4, 0.8, { fontSize: 18 });
  const flow = L(["carrier proteins move it across the membrane", "binds intracellular receptors", "activates transcription of specific genes"], ["운반 단백질이 세포막을 통과시킨다", "세포 안의 수용체와 결합한다", "특정 유전자의 전사를 활성화한다"]);
  flow.forEach((f, i) => {
    const y = 4.72 + i * 0.68;
    numBadge(s, i + 1, 7.2, y + 0.05, 0.4, C.accent6, 15);
    text(s, f, 7.75, y, 4.85, 0.55, { fontSize: 18, valign: "middle" });
  });
  s.addNotes(NOTE("steroidEx"));
};

SL.peptide = async () => {
  const s = contentSlide(null, L("PART 3 · PEPTIDE & AMINO ACID DERIVED", "PART 3 · 펩타이드·아미노산 유도체"), T_PART, L("Peptide Hormones Bind to Receptors on the Cell Surface", "펩타이드 호르몬은 세포 표면의 수용체에 결합한다"), "펩타이드 호르몬과 아미노산 유도체 호르몬은 대개 표적세포 표면의 수용체에 결합한다 (교재 그림 38-3 재구성)");
  const box = { x: 0.6, y: 1.55, w: 7.7, h: 5.3 };
  await art(s, svgDoc(box.w, box.h, FIG383), box.x, box.y, box.w, box.h, "Redrawn Figure 38-3: a peptide hormone binds a surface receptor, cyclic AMP is made, and enzymes are activated");
  lab(s, box, L("interstitial fluid", "세포간질액"), 4, 8, 140, { italic: true, color: C.accent4 });
  lab(s, box, L("peptide hormone\n(first messenger)", "펩타이드 호르몬\n(1차 전달자)"), 4, 200, 120, { bold: true, color: C.accent2, h: 0.75, fontSize: 14 });
  lab(s, box, L("receptor", "수용체"), 4, 300, 120, { bold: true, color: C.accent1, align: "right" });
  lab(s, box, L("plasma\nmembrane", "세포막"), 4, 470, 132, { color: C.accent4, align: "right", h: 0.55 });
  lab(s, box, L("cytoplasm", "세포질"), 190, 8, 160, { italic: true, color: C.accent4 });
  lab(s, box, "ATP", 300, 200, 76, { bold: true, align: "center" });
  lab(s, box, L("cAMP-synthesizing\nenzyme", "cAMP 합성 효소"), 190, 356, 150, { color: "B85B14", bold: true, h: 0.55, fontSize: 13 });
  lab(s, box, L("cyclic AMP\n(second messenger)", "고리형 AMP\n(2차 전달자)"), 300, 440, 170, { bold: true, color: C.accent6, h: 0.6 });
  lab(s, box, L("inactive enzyme", "비활성 효소"), 515, 400, 150, { color: C.accent4 });
  lab(s, box, L("active enzyme", "활성 효소"), 400, 190, 130, { color: C.accent1, bold: true });
  lab(s, box, L("reactant", "반응물"), 585, 352, 110, { color: "4A78C2", bold: true });
  lab(s, box, L("product", "생성물"), 640, 130, 110, { color: C.accent6, bold: true });
  lab(s, box, L("nucleus", "핵"), 640, 455, 110, { italic: true, color: "3F5F7F" });
  const B = [[200, 128], [250, 220], [410, 330], [560, 205]];
  B.forEach(([X, Y], i) => numBadge(s, i + 1, box.x + X / 100, box.y + Y / 100, 0.4, C.accent2, 15));
  const x0 = 8.6, w0 = 12.73 - x0;
  steps(s, L([
    [t("Being "), b("water-soluble"), t(", the hormone cannot cross the membrane; it binds a "), b("surface receptor"), t(".")],
    [t("Binding activates an enzyme that makes a "), b("second messenger"), t(", such as "), b("cyclic AMP"), t(" (from ATP).")],
    [t("The second messenger activates "), b("other enzymes"), t(".")],
    [t("The activated enzymes catalyze "), b("a chain of reactions"), t(".")],
  ], [
    [b("수용성"), t("이라 세포막을 통과하지 못하고, "), b("세포 표면의 수용체"), t("에 결합한다.")],
    [t("결합하면 효소가 활성화되어 "), b("고리형 AMP"), t(" 같은 "), b("2차 전달자"), t("를 만든다 (ATP로부터).")],
    [t("2차 전달자가 "), b("다른 효소들"), t("을 활성화한다.")],
    [t("활성화된 효소들이 "), b("연쇄 반응"), t("을 촉매한다.")],
  ]), x0, 1.55, w0, 1.22, { col: C.accent2, size: 18 });
  text(s, L([b("Other second messengers: "), t("modified lipids, Ca²⁺, nitric oxide gas")], [b("다른 2차 전달자: "), t("변형된 지질, 칼슘 이온(Ca²⁺), 일산화질소 기체")]), x0, 6.45, w0, 0.45, { fontSize: 15, color: C.accent4 });
  s.addNotes(NOTE("peptide"));
};

SL.epinephrine = async () => {
  const s = contentSlide(null, L("PART 3 · PEPTIDE & AMINO ACID DERIVED", "PART 3 · 펩타이드·아미노산 유도체"), T_PART, L("One Hormone, Different Responses: Epinephrine", "같은 호르몬, 다른 반응: 에피네프린"), "같은 호르몬, 같은 2차 전달자라도 세포마다 반응이 다르다 — 에피네프린");
  card(s, 0.6, 1.55, 3.6, 5.3, { fill: C.text2, r: 0.16 });
  await iconCircle(s, 1.75, 1.85, 1.3, fa.FaBolt, { bg: C.accent3, fg: HEX.ink, name: "emergency" });
  text(s, L([b("Epinephrine", { color: C.accent5, fontSize: 26, breakLine: true }), t("(adrenaline)", { color: C.background1, breakLine: true }), t("an amino acid derived hormone that prepares the body for ", { color: C.background1 }), b("emergencies", { color: C.accent3 })], [b("에피네프린", { color: C.accent5, fontSize: 26, breakLine: true }), t("(아드레날린)", { color: C.background1, breakLine: true }), b("응급 상황", { color: C.accent3 }), t("에 몸을 대비시키는 아미노산 유도체 호르몬", { color: C.background1 })]), 0.85, 3.3, 3.1, 1.9, { fontSize: 18, align: "center" });
  s.addShape(S.LINE, { x: 0.9, y: 5.3, w: 3.0, h: 0, line: { color: C.accent5, width: 1 } });
  text(s, L([t("Both cells make ", { color: C.background1 }), b("cyclic AMP", { color: C.accent5 }), t(" — the response depends on the ", { color: C.background1 }), b("type of target cell", { color: C.accent3 })], [t("두 세포 모두 ", { color: C.background1 }), b("고리형 AMP", { color: C.accent5 }), t("를 만든다 — 반응은 ", { color: C.background1 }), b("표적세포의 종류", { color: C.accent3 }), t("에 달려 있다", { color: C.background1 })]), 0.85, 5.4, 3.1, 1.35, { fontSize: 17, align: "center", valign: "middle" });
  const rows = [
    { y: 1.55, I: gi.GiHeartOrgan, col: C.accent1, cell: L("Heart muscle cells", "심장근육 세포"), what: L([t("cAMP makes the cells "), b("contract more strongly")], [t("cAMP가 세포를 "), b("더 강하게 수축"), t("시킨다")]), res: L("↑ blood flow", "혈류 증가") },
    { y: 4.3, I: gi.GiLiver, col: C.accent3, cell: L("Liver cells", "간세포"), what: L([t("cAMP activates enzymes that "), b("break down glycogen"), t(" to glucose")], [t("cAMP가 "), b("글리코겐을 포도당으로 분해"), t("하는 효소를 활성화한다")]), res: L("glucose into the blood → quick energy", "포도당이 혈액으로 → 빠른 에너지원") },
  ];
  for (const r of rows) {
    arrow(s, 4.25, 4.2, 4.75, r.y + 1.27, { col: C.accent4, w: 3 });
    card(s, 4.8, r.y, 7.93, 2.55, { fill: C.background2, r: 0.16 });
    await iconCircle(s, 5.1, r.y + 0.72, 1.1, r.I, { bg: r.col, name: r.cell });
    text(s, r.cell, 6.45, r.y + 0.2, 6.0, 0.5, { fontSize: 22, bold: true, color: r.col });
    text(s, r.what, 6.45, r.y + 0.75, 6.0, 0.95, { fontSize: 20 });
    text(s, [b("⇒ " + r.res, { color: C.text2 })], 6.45, r.y + 1.75, 6.0, 0.55, { fontSize: 20 });
  }
  s.addNotes(NOTE("epinephrine"));
};

SL.insulin = async () => {
  const s = contentSlide(null, "CASE STUDY", T_CASE, L("Case Study Continued: Insulin Resistance", "Case Study: 인슐린 저항성"), "Case Study 계속 — 인슐린 저항성: 인슐린은 표적세포에 어떻게 작용하는가");
  text(s, L([b("Insulin"), t(" — a large, water-soluble (peptide) hormone that binds receptors on the "), b("outside surface"), t(" of muscle, fat, and several other cell types")], [b("인슐린"), t(" — 크고 물에 녹는 (펩타이드) 호르몬으로, 근육·지방 등 여러 세포의 "), b("바깥 표면"), t("에 있는 수용체에 결합한다")]), 0.6, 1.5, 12.13, 0.8, { fontSize: 20, valign: "middle" });
  const flow = [
    { I: fa.FaSyringe, col: C.accent2, t: L("Insulin binds its surface receptor", "인슐린이 표면 수용체에 결합") },
    { I: fa.FaCogs, col: C.accent2, t: L("Activated proteins stimulate or inhibit many enzymes", "활성화된 단백질이 여러 효소를 촉진·억제") },
    { I: fa.FaSyncAlt, col: C.accent2, t: L("A cascade of reactions moves glucose transporters to the membrane", "연쇄 반응으로 포도당 수송 단백질이 세포막으로 이동") },
    { I: gi.GiCubes, col: C.accent6, t: L("Glucose diffuses into the cell", "포도당이 세포 안으로 확산") },
  ];
  const w = 2.75, gap = 0.377;
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + i * (w + gap), f = flow[i];
    card(s, x, 2.45, w, 2.3, { fill: C.background2, r: 0.14 });
    await iconCircle(s, x + (w - 0.8) / 2, 2.6, 0.8, f.I, { bg: f.col, name: "step " + (i + 1) });
    text(s, f.t, x + 0.15, 3.5, w - 0.3, 1.15, { fontSize: 17, bold: true, align: "center", valign: "middle" });
    if (i < 3) arrow(s, x + w + 0.04, 3.6, x + w + gap - 0.04, 3.6, { col: C.accent4, w: 3 });
  }
  card(s, 0.6, 4.95, 7.3, 1.9, { fill: C.accent1, transparency: 87, r: 0.16 });
  await ic(s, fa.FaExclamationTriangle, HEX.coral, 0.85, 5.15, 0.55, "warning");
  text(s, L([b("The dark side: ", { color: C.accent1 }), t("excessive insulin, especially with fasting → blood glucose drops very low → "), b("insulin shock"), t(" (the brain shuts down; fainting, coma, even death)")], [b("어두운 면: ", { color: C.accent1 }), t("인슐린이 지나치게 많으면, 특히 굶은 상태에서는 → 혈당이 매우 낮아짐 → "), b("인슐린 쇼크"), t(" (뇌 기능 정지, 실신, 혼수, 사망까지)")]), 1.55, 5.0, 6.2, 1.8, { fontSize: 18, valign: "middle" });
  card(s, 8.1, 4.95, 4.63, 1.9, { fill: C.accent3, transparency: 80, r: 0.16 });
  text(s, L([b("Yet this never happens in a properly functioning body.", { breakLine: true }), t("Why not? → ", { color: C.accent4 }), b("feedback", { color: C.accent1 }), t(" (next)", { color: C.accent4 })], [b("하지만 정상적인 몸에서는 절대 일어나지 않는다.", { breakLine: true }), t("왜? → ", { color: C.accent4 }), b("피드백", { color: C.accent1 }), t(" (다음 장)", { color: C.accent4 })]), 8.35, 5.0, 4.2, 1.8, { fontSize: 18, valign: "middle" });
  s.addNotes(NOTE("insulin"));
};

SL.compare = async () => {
  const s = contentSlide(null, L("PART 3 · PEPTIDE & AMINO ACID DERIVED", "PART 3 · 펩타이드·아미노산 유도체"), T_PART, L("Two Routes from Hormone to Response", "호르몬이 반응을 일으키는 두 경로"), "정리 — 호르몬이 반응을 일으키는 두 경로");
  const x0 = 0.6, cw = [3.0, 4.565, 4.565], hdrH = 0.7, rowH = 0.75;
  const head = [L("", ""), L("Steroid hormones (and thyroxine)", "스테로이드 호르몬 (티록신 포함)"), L("Peptide & amino acid derived hormones", "펩타이드·아미노산 유도체 호르몬")];
  const hcol = [C.background2, COL.steroid, COL.peptide];
  const rows = L([
    ["Solubility", "lipid-soluble", "water-soluble"],
    ["Plasma membrane", "diffuse through it (thyroxine: carrier proteins)", "cannot cross it"],
    ["Receptor", "inside the cell (cytoplasm or nucleus)", "on the cell surface"],
    ["Inside the cell", "hormone–receptor complex binds DNA", "second messenger (e.g., cyclic AMP)"],
    ["Main effect", "gene transcription → new proteins", "activate or inhibit enzymes → metabolism"],
    ["Examples", "testosterone, thyroxine", "insulin, epinephrine"],
  ], [
    ["용해성", "지용성", "수용성"],
    ["세포막", "통과해 확산 (티록신은 운반 단백질)", "통과하지 못함"],
    ["수용체", "세포 안 (세포질 또는 핵)", "세포 표면"],
    ["세포 안에서", "호르몬-수용체 복합체가 DNA에 결합", "2차 전달자 (예: 고리형 AMP)"],
    ["주된 효과", "유전자 전사 → 새 단백질", "효소 활성화·억제 → 물질대사"],
    ["예", "테스토스테론, 티록신", "인슐린, 에피네프린"],
  ]);
  let x = x0;
  for (let c = 0; c < 3; c++) {
    if (c > 0) s.addText(head[c], { shape: S.ROUNDED_RECTANGLE, x: x + 0.05, y: 1.55, w: cw[c] - 0.1, h: hdrH, rectRadius: 0.12, fill: { color: hcol[c] }, line: { type: "none" }, fontSize: 19, bold: true, color: c === 1 ? C.text1 : C.background1, align: "center", valign: "middle", margin: 0.05, isTextBox: true });
    x += cw[c];
  }
  rows.forEach((r, i) => {
    const y = 1.55 + hdrH + 0.08 + i * rowH;
    if (i % 2 === 0) s.addShape(S.RECTANGLE, { x: x0, y, w: 12.13, h: rowH, fill: { color: C.background2 }, line: { type: "none" } });
    let xx = x0;
    r.forEach((cell, c) => {
      text(s, cell, xx + 0.2, y, cw[c] - 0.35, rowH, { fontSize: c === 0 ? 18 : 18, bold: c === 0, color: c === 0 ? C.text2 : C.text1, valign: "middle", align: c === 0 ? "left" : "center" });
      xx += cw[c];
    });
  });
  s.addNotes(NOTE("compare"));
};

SL.negfb = async () => {
  const s = contentSlide(null, L("PART 4 · FEEDBACK", "PART 4 · 피드백"), T_PART, L("Negative Feedback Regulates Most Hormone Release", "호르몬 분비는 대개 음성피드백으로 조절된다"), "호르몬 분비는 대개 음성피드백으로 조절된다 — 항이뇨호르몬(ADH)의 예");
  card(s, 0.6, 1.55, 12.13, 1.05, { fill: C.accent2, transparency: 85, r: 0.16 });
  text(s, L([b("Negative feedback", { color: C.accent2 }), t(" — a change causes responses that "), b("counteract the change"), t(" and restore the system to its original condition.")], [b("음성피드백", { color: C.accent2 }), t(" — 변화가 "), b("그 변화를 거스르는"), t(" 반응을 일으켜, 시스템을 원래 상태로 되돌린다.")]), 0.9, 1.55, 11.6, 1.05, { fontSize: 21, valign: "middle" });
  const lanes = [
    { y: 2.85, col: C.accent1, chain: [
      [fa.FaRunning, L("Jog on a hot day: lose about 1 L (a quart) of water in sweat", "더운 날 달리기: 땀으로 물 약 1 L를 잃음")],
      [fa.FaBrain, L("Pituitary gland releases ADH", "뇌하수체가 ADH를 분비")],
      [gi.GiKidneys, L("Kidneys reabsorb water", "콩팥이 물을 재흡수")],
      [fa.FaTint, L("Small amount of very concentrated urine", "아주 진한 소변을 조금만 만듦")],
    ] },
    { y: 4.95, col: C.accent2, chain: [
      [fa.FaGlassWhiskey, L("Drink 2 L — twice what you lost", "잃은 양의 두 배인 물 2 L를 마심")],
      [fa.FaBrain, L("Blood volume back to normal → ADH secretion turned off", "혈액량이 정상으로 → ADH 분비 중단")],
      [gi.GiKidneys, L("Kidneys stop reabsorbing the extra water", "콩팥이 여분의 물을 재흡수하지 않음")],
      [fa.FaTint, L("Watery urine removes the extra water", "묽은 소변으로 여분의 물을 내보냄")],
    ] },
  ];
  const w = 2.82, gap = 0.283;
  for (const ln of lanes) {
    for (let i = 0; i < 4; i++) {
      const x = 0.6 + i * (w + gap), [I, str] = ln.chain[i];
      card(s, x, ln.y, w, 1.9, { fill: i === 0 ? ln.col : C.background2, transparency: i === 0 ? 85 : undefined, r: 0.14 });
      await iconCircle(s, x + 0.18, ln.y + 0.2, 0.62, I, { bg: ln.col, name: str });
      text(s, str, x + 0.18, ln.y + 0.9, w - 0.3, 0.95, { fontSize: 16, bold: i === 0 });
      if (i < 3) arrow(s, x + w + 0.03, ln.y + 0.95, x + w + gap - 0.03, ln.y + 0.95, { col: ln.col, w: 3 });
    }
  }
  s.addNotes(NOTE("negfb"));
};

SL.posfb = async () => {
  const s = contentSlide(null, L("PART 4 · FEEDBACK", "PART 4 · 피드백"), T_PART, L("Positive Feedback: Rare and Temporary", "양성피드백: 드물고 일시적이다"), "드물게는 양성피드백이 호르몬 분비를 일시적으로 조절한다 — 출산과 옥시토신");
  card(s, 0.6, 1.55, 4.6, 5.3, { fill: C.accent1, transparency: 87, r: 0.16 });
  text(s, L([b("Positive feedback", { color: C.accent1, fontSize: 24, breakLine: true }), t("a change produces a response that "), b("enhances the change"), t(".")], [b("양성피드백", { color: C.accent1, fontSize: 24, breakLine: true }), t("변화가 "), b("그 변화를 더 키우는"), t(" 반응을 일으킨다.")]), 0.9, 1.75, 4.05, 1.6, { fontSize: 20 });
  text(s, L([b("It cannot continue indefinitely.", { breakLine: true }), t("When the infant is born, the cervix is no longer stretched, so oxytocin release stops.")], [b("양성피드백은 무한히 계속될 수 없다.", { breakLine: true }), t("아기가 태어나면 자궁경부가 더 이상 늘어나지 않으므로, 옥시토신 분비가 멈춘다.")]), 0.9, 3.55, 4.05, 2.0, { fontSize: 19 });
  await iconCircle(s, 0.95, 5.75, 0.85, fa.FaBaby, { bg: C.accent1, name: "birth" });
  text(s, L("birth ends the loop", "출산이 고리를 끝낸다"), 1.95, 5.75, 3.0, 0.85, { fontSize: 18, bold: true, color: C.accent1, valign: "middle" });
  // loop of four nodes around a centre
  const cx = 8.95, cy = 4.2, R = 1.95;
  s.addShape(S.OVAL, { x: cx - R, y: cy - R, w: 2 * R, h: 2 * R, fill: { type: "none" }, line: { color: C.accent1, width: 3, dashType: "dash" }, objectName: "loop" });
  text(s, L("more and more", "점점 더 강하게"), cx - 0.95, cy - 0.45, 1.9, 0.9, { fontSize: 17, bold: true, italic: true, color: C.accent1, align: "center", valign: "middle" });
  await ic(s, fa.FaSyncAlt, HEX.coral, cx - 0.25, cy + 0.35, 0.5, "loop");
  const nodes = L([
    "Uterine contractions push the baby’s head against the cervix",
    "Cervix stretches",
    "Nerve signals to the mother’s brain → oxytocin released",
    "Oxytocin → stronger uterine contractions",
  ], [
    "자궁 수축이 아기의 머리를 자궁경부 쪽으로 민다",
    "자궁경부가 늘어난다",
    "어머니의 뇌로 신경 신호 → 옥시토신 분비",
    "옥시토신 → 더 강한 자궁 수축",
  ]);
  const pos = [[cx, cy - R], [cx + R + 0.3, cy], [cx, cy + R], [cx - R - 0.3, cy]];
  const bw = [3.6, 2.2, 3.6, 2.2], bh = 1.0;
  for (let i = 0; i < 4; i++) {
    const [px, py] = pos[i];
    s.addText(nodes[i], { shape: S.ROUNDED_RECTANGLE, x: px - bw[i] / 2, y: py - bh / 2, w: bw[i], h: bh, rectRadius: 0.14, fill: { color: HEX.white }, line: { color: C.accent1, width: 2 }, fontSize: 17, bold: i === 2, color: C.text1, align: "center", valign: "middle", margin: 0.08, isTextBox: true });
  }
  // arrowheads (clockwise) on the circle between nodes
  const ah = [[45], [135], [225], [315]];
  for (const [deg] of ah) {
    const a = (deg * Math.PI) / 180, x = cx + R * Math.cos(a - Math.PI / 2), y = cy + R * Math.sin(a - Math.PI / 2);
    s.addShape(S.ISOSCELES_TRIANGLE, { x: x - 0.17, y: y - 0.17, w: 0.34, h: 0.34, rotate: deg + 90, fill: { color: C.accent1 }, line: { type: "none" } });
  }
  s.addNotes(NOTE("posfb"));
};

SL.summary = async () => {
  const s = contentSlide(null, L("SUMMARY", "요약"), T_REV, L("Key Concepts", "핵심 개념"), "핵심 개념 — 교재 Summary of Key Concepts 38.2");
  const rows = [
    { I: fa.FaFlask, col: C.accent3, h: L("Three classes", "세 종류"), d: L([t("Vertebrate endocrine hormones are "), b("peptides"), t(", "), b("amino acid derivatives"), t(", or "), b("steroids"), t(".")], [t("척추동물의 내분비호르몬은 "), b("펩타이드"), t(", "), b("아미노산 유도체"), t(", "), b("스테로이드"), t(" 중 하나다.")]) },
    { I: fa.FaDna, col: C.accent3, h: L("Inside the cell", "세포 안"), d: L([b("Steroids"), t(" (and thyroxine) bind receptors inside the cell; the complex changes the "), b("transcription of specific genes"), t(".")], [b("스테로이드"), t("(와 티록신)는 세포 안의 수용체에 결합하고, 그 복합체가 "), b("특정 유전자의 전사"), t("를 바꾼다.")]) },
    { I: fa.FaKey, col: C.accent2, h: L("On the surface", "세포 표면"), d: L([b("Peptide and amino acid derived"), t(" hormones bind surface receptors → "), b("second messengers"), t(" (e.g., cyclic AMP) alter metabolism, gene transcription, or both.")], [b("펩타이드·아미노산 유도체"), t(" 호르몬은 표면 수용체에 결합 → "), b("2차 전달자"), t("(예: 고리형 AMP)가 물질대사나 유전자 전사, 또는 둘 다를 바꾼다.")]) },
    { I: fa.FaSyncAlt, col: C.accent1, h: L("Feedback", "피드백"), d: L([t("Hormone release is usually regulated by "), b("negative feedback"), t("; rarely, as in childbirth, by temporary "), b("positive feedback"), t(".")], [t("호르몬 분비는 대개 "), b("음성피드백"), t("으로 조절되고, 출산처럼 드물게 일시적인 "), b("양성피드백"), t("으로 조절된다.")]) },
  ];
  for (let i = 0; i < rows.length; i++) {
    const y = 1.55 + i * 1.33, r = rows[i];
    card(s, 0.6, y, 12.13, 1.18, { fill: C.background2, r: 0.14 });
    await iconCircle(s, 0.85, y + 0.22, 0.74, r.I, { bg: r.col, name: r.h });
    text(s, r.h, 1.8, y, 2.3, 1.18, { fontSize: 20, bold: true, color: r.col, valign: "middle" });
    text(s, r.d, 4.1, y, 8.45, 1.18, { fontSize: 19, valign: "middle" });
  }
  s.addNotes(NOTE("summary"));
};

// ---- quiz: one slide for the question, one with the answer revealed
const QUIZ = {
  1: {
    q: L("Testosterone is a steroid hormone. Which statement correctly describes how it acts on a target cell?", "테스토스테론은 스테로이드 호르몬이다. 테스토스테론이 표적세포에 작용하는 방식으로 옳은 것은?"),
    opts: L([
      "It is water-soluble, so it binds a receptor on the cell surface.",
      "It diffuses through the plasma membrane and binds a receptor inside the cell; the complex changes gene transcription.",
      "Inside the cell it becomes cyclic AMP, which acts as the first messenger.",
      "It changes every cell it enters, because every cell has a receptor for it.",
    ], [
      "물에 잘 녹으므로 세포 표면의 수용체에 결합한다.",
      "세포막을 통과해 확산한 뒤 세포 안의 수용체와 결합하고, 그 복합체가 유전자 전사를 바꾼다.",
      "세포 안에서 고리형 AMP가 되어 1차 전달자로 작용한다.",
      "모든 세포에 수용체가 있으므로, 들어가는 모든 세포를 변화시킨다.",
    ]),
    ans: 1,
    why: L([b("Steroids are lipid-soluble"), t(" → they cross the membrane and act through receptors inside the cell. (A) describes peptide hormones; (C) cyclic AMP is a "), b("second"), t(" messenger made by peptide-hormone pathways; (D) steroids enter every cell, but "), b("only cells with receptors respond"), t(".")], [b("스테로이드는 지용성"), t(" → 세포막을 통과해 세포 안의 수용체를 통해 작용한다. (A)는 펩타이드 호르몬의 설명이다. (C) 고리형 AMP는 펩타이드 호르몬 경로에서 만들어지는 "), b("2차"), t(" 전달자다. (D) 스테로이드는 모든 세포에 들어가지만 "), b("수용체가 있는 세포만 반응한다"), t(".")]),
  },
  2: {
    q: L("After jogging, you have lost about 1 L of water in sweat. You then drink 2 L of water. What happens next?", "달리기를 하며 땀으로 물을 약 1 L 잃은 뒤, 물을 2 L 마셨다. 이어서 일어나는 일로 옳은 것은?"),
    opts: L([
      "ADH secretion rises, and the kidneys make concentrated urine — positive feedback",
      "ADH secretion is turned off, and the kidneys make watery urine — negative feedback",
      "ADH secretion rises, and the kidneys make watery urine — negative feedback",
      "ADH secretion is turned off, and the kidneys make concentrated urine — positive feedback",
    ], [
      "ADH 분비가 늘고 콩팥이 진한 소변을 만든다 — 양성피드백",
      "ADH 분비가 멈추고 콩팥이 묽은 소변을 만든다 — 음성피드백",
      "ADH 분비가 늘고 콩팥이 묽은 소변을 만든다 — 음성피드백",
      "ADH 분비가 멈추고 콩팥이 진한 소변을 만든다 — 양성피드백",
    ]),
    ans: 1,
    why: L([t("Extra water raises blood volume → "), b("ADH is turned off"), t(" → the kidneys stop reabsorbing water and produce "), b("watery urine"), t(" → blood volume returns to normal. The response counteracts the change: "), b("negative feedback"), t(".")], [t("여분의 물로 혈액량이 늘면 → "), b("ADH 분비가 멈추고"), t(" → 콩팥이 물을 재흡수하지 않아 "), b("묽은 소변"), t("이 나오고 → 혈액량이 정상으로 돌아온다. 반응이 변화를 거스르므로 "), b("음성피드백"), t("이다.")]),
  },
};
async function quizSlide(n, reveal) {
  const Q = QUIZ[n];
  const s = contentSlide(null, (reveal ? L("ANSWER ", "정답 ") : L("QUIZ ", "퀴즈 ")) + n, reveal ? { col: C.accent6, txt: C.background1 } : T_QUIZ, reveal ? L(`Quiz ${n} — Answer`, `퀴즈 ${n} — 정답`) : L(`Quiz ${n}`, `퀴즈 ${n}`), reveal ? `퀴즈 ${n} 정답과 풀이` : `퀴즈 ${n} — 문제`);
  card(s, 0.6, 1.5, 12.13, 1.15, { fill: C.text2, r: 0.16 });
  await ic(s, fa.FaQuestionCircle, reveal ? HEX.ice : HEX.amber, 0.88, 1.75, 0.65, "question");
  text(s, Q.q, 1.8, 1.5, 10.7, 1.15, { fontSize: 21, bold: true, color: C.background1, valign: "middle" });
  const w = 5.95, gap = 0.23, h = reveal ? 1.18 : 1.6, y0 = 2.85;
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * (w + gap), y = y0 + Math.floor(i / 2) * (h + 0.17);
    const right = reveal && i === Q.ans, faded = reveal && i !== Q.ans;
    card(s, x, y, w, h, { fill: right ? C.accent6 : C.background2, transparency: right ? 80 : undefined, line: right ? C.accent6 : undefined, r: 0.14 });
    s.addText("ABCD"[i], { shape: S.OVAL, x: x + 0.2, y: y + (h - 0.6) / 2, w: 0.6, h: 0.6, fill: { color: right ? C.accent6 : faded ? "B8C2CC" : C.accent1 }, line: { type: "none" }, fontSize: 20, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
    text(s, Q.opts[i], x + 1.0, y, w - 1.6, h, { fontSize: reveal ? 16 : 18, valign: "middle", color: faded ? "8A96A3" : C.text1, bold: right });
    if (right) await ic(s, fa.FaCheckCircle, HEX.green, x + w - 0.6, y + (h - 0.45) / 2, 0.45, "correct");
  }
  if (!reveal) {
    await ic(s, fa.FaLightbulb, HEX.amber, 0.65, 6.3, 0.45, "hint");
    text(s, L("Think it over, then call out your answer: A, B, C, or D?", "잠시 생각해 보고 답을 말해 주세요: A, B, C, D 중 무엇일까요?"), 1.25, 6.25, 11.4, 0.55, { fontSize: 18, italic: true, color: C.accent4, valign: "middle" });
  }
  if (reveal) {
    card(s, 0.6, 5.6, 12.13, 1.25, { fill: C.accent3, transparency: 82, r: 0.14 });
    text(s, Q.why, 0.9, 5.6, 11.6, 1.25, { fontSize: 16, valign: "middle" });
  }
  s.addNotes(NOTE(`quiz${n}${reveal ? "a" : ""}`));
}
SL.quiz1 = () => quizSlide(1, false);
SL.quiz1a = () => quizSlide(1, true);
SL.quiz2 = () => quizSlide(2, false);
SL.quiz2a = () => quizSlide(2, true);

SL.refs = async () => {
  const s = contentSlide(null, L("REFERENCES", "참고 자료"), T_REV, L("References & Credits", "참고 자료 및 출처"), "참고 자료 및 출처");
  text(s, bl(L([
    [b("Main textbook: "), t("Audesirk, Audesirk & Byers, "), t("Biology: Life on Earth with Physiology", { italic: true }), t(", Ch. 38 “Chemical Control of the Animal Body: The Endocrine System” — 38.2 (pp. 718–720) and Chapter Review (pp. 731–732).")],
    [b("Diagrams: "), t("steroid hormone action (after textbook Fig. 38-2) and second-messenger action (after Fig. 38-3) were redrawn for this presentation; the feedback diagrams and comparison table were made from the textbook text.")],
    [b("Icons: "), t("Font Awesome (CC BY 4.0), game-icons.net (CC BY 3.0), Tabler Icons (MIT), via react-icons.")],
    [b("Quiz: "), t("two multiple-choice questions written for this presentation from the 38.2 text.")],
  ], [
    [b("주 교재: "), t("Audesirk, Audesirk & Byers, "), t("Biology: Life on Earth with Physiology", { italic: true }), t(", 38장 “Chemical Control of the Animal Body: The Endocrine System” — 38.2 (pp. 718–720), Chapter Review (pp. 731–732)")],
    [b("도식: "), t("스테로이드 호르몬의 작용(교재 그림 38-2)과 2차 전달자를 통한 작용(그림 38-3)은 이 발표를 위해 새로 그렸고, 피드백 도식과 비교표는 교재 본문을 바탕으로 만들었다.")],
    [b("아이콘: "), t("Font Awesome (CC BY 4.0), game-icons.net (CC BY 3.0), Tabler Icons (MIT), react-icons 사용")],
    [b("퀴즈: "), t("38.2 본문을 바탕으로 이 발표를 위해 만든 객관식 두 문제")],
  ]), { gap: 14 }), 0.6, 1.6, 12.13, 5.2, { fontSize: 18 });
  s.addNotes(NOTE("refs"));
};

const ORDER = ["§Opening", "title", "roadmap",
  "§1. Three Classes", "classes", "effects",
  "§2. Steroid Hormones", "steroid", "steroidEx",
  "§3. Peptide & Amino Acid Derived", "peptide", "epinephrine", "insulin", "compare",
  "§4. Feedback", "negfb", "posfb",
  "§Wrap-up", "summary", "quiz1", "quiz1a", "quiz2", "quiz2a", "refs"];
const SECTION_KO = { "Opening": "도입", "1. Three Classes": "1. 호르몬의 세 종류", "2. Steroid Hormones": "2. 스테로이드 호르몬", "3. Peptide & Amino Acid Derived": "3. 펩타이드·아미노산 유도체 호르몬", "4. Feedback": "4. 피드백", "Wrap-up": "마무리 · 퀴즈" };

async function build() {
  for (const item of ORDER) {
    if (item.startsWith("§")) {
      CURRENT_SECTION = L(item.slice(1), SECTION_KO[item.slice(1)]);
      pres.addSection({ title: CURRENT_SECTION });
      continue;
    }
    if (!SL[item]) throw new Error(`unknown slide id "${item}"`);
    const before = OUTLINE.length;
    await SL[item]();
    OUTLINE[before].id = item;
    OUTLINE[before].section = ORDER.slice(0, ORDER.indexOf(item)).filter((x) => x.startsWith("§")).pop().slice(1); // English section key
  }
}

(async () => {
  await build();
  await pres.writeFile({ fileName: OUT });
  const JSZip = require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  // Theme: pptxgenjs writes Office's stock palette, so write this deck's colors and name into the theme,
  // and give East-Asian text a theme font so Korean runs resolve to Malgun Gothic (맑은 고딕).
  const part = "ppt/theme/theme1.xml";
  const SLOTS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
  const scheme = `<a:clrScheme name="${THEME.name}">` + SLOTS.map((k) => `<a:${k}><a:srgbClr val="${THEME.colors[k]}"/></a:${k}>`).join("") + "</a:clrScheme>";
  let xml = await zip.file(part).async("string");
  xml = xml
    .replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, () => scheme)
    .replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, (_, head) => `${head}${THEME.name}"`)
    .replace(/<a:ea typeface=""\/>/g, '<a:ea typeface="맑은 고딕"/>');
  if (!xml.includes(scheme)) throw new Error("theme color scheme not found in " + part);
  zip.file(part, xml);
  // pptxgenjs 4.0.1 writes a <a:pPr> before every run of a multi-run paragraph (schema-invalid, and the
  // later buNone blocks cancel bullets). Keep only the leading pPr of each paragraph, and set eaLnBrk="0"
  // so Korean wraps at word boundaries instead of mid-word.
  const PPR = /<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g;
  let fixedParas = 0;
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/.test(n))) {
    let sx = await zip.file(name).async("string");
    sx = sx.replace(/<a:p>([\s\S]*?)<\/a:p>/g, (m, inner) => {
      const lead = inner.match(/^\s*(<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>))/);
      const first = lead ? lead[1] : null;
      let rest = first ? inner.slice(inner.indexOf(first) + first.length) : inner;
      const before = rest.length;
      rest = rest.replace(PPR, "");
      if (rest.length !== before) fixedParas++;
      let ppr = first || "<a:pPr/>";
      if (!/eaLnBrk=/.test(ppr)) ppr = ppr.replace(/^<a:pPr/, '<a:pPr eaLnBrk="0"');
      return "<a:p>" + ppr + rest + "</a:p>";
    });
    // Keep a Korean gloss on the same line as the word before it ("enzyme (효소)"): the space before
    // "(" + Hangul becomes a no-break space, both inside one run and across a run boundary.
    const HANGUL_PAREN = /\((?=[가-힣])/.source;
    sx = sx.replace(/(<a:t(?:\s[^>]*)?>)([^<]*)(<\/a:t>)/g, (m, open, body, close) => open + body.replace(new RegExp(" " + HANGUL_PAREN, "g"), " (") + close);
    sx = sx.replace(new RegExp(" (</a:t></a:r><a:r>(?:(?!</a:r>)[\\s\\S])*?<a:t(?:\\s[^>]*)?>)" + HANGUL_PAREN, "g"), " $1(");
    // Korean deck: tag the slide text as Korean so PowerPoint does not spell-check it as English.
    if (KO) sx = sx.replace(/lang="en-US"/g, 'lang="ko-KR"');
    zip.file(name, sx);
  }
  console.log("paragraphs repaired:", fixedParas);
  fs.writeFileSync(OUT, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("wrote", OUT);

  // Export the read-aloud script (speaker notes) as Markdown and Word files next to the English deck.
  // The Korean deck has the same slides in the same order, so it shares that script.
  if (!KO) {
    const syllables = (str) => (str.match(/[가-힣]/g) || []).length + Math.ceil((str.match(/[A-Za-z]/g) || []).length / 3) + (str.match(/[0-9]/g) || []).length;
    const total = OUTLINE.reduce((n, o) => n + syllables(NOTE(o.id)), 0);
    const minutes = Math.round(total / 300); // ~300 syllables per minute of presenting
    const md = [
      "# 38.2 내분비호르몬은 어떻게 효과를 발휘하는가? — 발표 대본",
      "",
      `슬라이드 ${OUTLINE.length}장 · 그대로 읽으면 약 ${minutes}분. PowerPoint 슬라이드 노트에도 같은 대본이 들어 있습니다.`,
      "",
      ...OUTLINE.flatMap((o, i) => [`## ${i + 1}. ${o.title}`, "", `*${o.kr}*`, "", NOTE(o.id).split("\n").join("\n\n"), ""]),
    ].join("\n");
    const mdPath = OUT.replace(/\.pptx$/i, "_script.md");
    fs.writeFileSync(mdPath, md);
    console.log("wrote", mdPath, `(about ${minutes} min to read aloud)`);

    const docxPath = OUT.replace(/\.pptx$/i, "_script.docx");
    fs.writeFileSync(docxPath, await scriptDocx(minutes));
    console.log("wrote", docxPath);
  }
})().catch((e) => { console.error(e); process.exit(1); });

// ---------------------------------------------------------------- Word script
// The same read-aloud script as a Word file: one page per part,
// slide number + title + Korean subtitle above each slide's script.
async function scriptDocx(minutes) {
  const D = require("docx");
  const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Header, Footer, PageNumber, BorderStyle } = D;
  const FONT = "맑은 고딕";
  const LANG = { value: "en-US", eastAsia: "ko-KR" };
  const PART = {
    "Opening": "도입",
    "1. Three Classes": "Part 1 · 내분비호르몬의 세 종류",
    "2. Steroid Hormones": "Part 2 · 스테로이드 호르몬",
    "3. Peptide & Amino Acid Derived": "Part 3 · 펩타이드·아미노산 유도체 호르몬",
    "4. Feedback": "Part 4 · 음성피드백과 양성피드백",
    "Wrap-up": "마무리 · 퀴즈",
  };
  const muted = (text, size = 20) => new TextRun({ text, size, color: HEX.slate });
  const TITLE = "38.2 내분비호르몬은 어떻게 효과를 발휘하는가? — 발표 대본";
  const body = [
    new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun(TITLE)] }),
    new Paragraph({ spacing: { after: 60 }, children: [muted("How Do Endocrine Hormones Produce Their Effects?", 22)] }),
    new Paragraph({
      spacing: { after: 240 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "C9D3DC", space: 8 } },
      children: [muted(`슬라이드 ${OUTLINE.length}장 · 그대로 읽으면 약 ${minutes}분 (퀴즈 푸는 시간 별도) · PowerPoint 슬라이드 노트에도 같은 대본이 들어 있습니다.`)],
    }),
  ];
  let lastPart = null;
  OUTLINE.forEach((o, i) => {
    if (o.section !== lastPart) {
      body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: lastPart !== null, children: [new TextRun(PART[o.section] || o.section)] }));
      lastPart = o.section;
    }
    body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: `슬라이드 ${i + 1}`, color: HEX.teal }), new TextRun(`   ${o.title}`)] }));
    body.push(new Paragraph({ keepNext: true, spacing: { after: 120 }, children: [muted(o.kr)] }));
    for (const line of NOTE(o.id).split("\n")) body.push(new Paragraph({ children: [new TextRun(line)] }));
  });
  const doc = new Document({
    title: TITLE,
    description: "General Biology 38.2 — read-aloud presentation script",
    styles: {
      default: {
        document: { run: { font: FONT, size: 24, language: LANG }, paragraph: { spacing: { line: 360, after: 160 } } },
        title: { run: { font: FONT, size: 34, bold: true, color: HEX.navy }, paragraph: { spacing: { before: 0, after: 80 }, keepNext: true } },
        heading1: { run: { font: FONT, size: 30, bold: true, color: HEX.navy }, paragraph: { spacing: { before: 120, after: 160 }, keepNext: true, outlineLevel: 0 } },
        heading2: { run: { font: FONT, size: 25, bold: true, color: HEX.navy }, paragraph: { spacing: { before: 320, after: 40 }, keepNext: true, outlineLevel: 1 } },
      },
    },
    sections: [{
      properties: { page: { margin: { top: 1247, bottom: 1247, left: 1304, right: 1304 } } },
      headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 0 }, children: [muted("38.2 내분비호르몬 · 발표 대본", 16)] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: [new TextRun({ children: [PageNumber.CURRENT, " / ", PageNumber.TOTAL_PAGES], size: 16, color: HEX.slate })] })] }) },
      children: body,
    }],
  });
  return Packer.toBuffer(doc);
}
