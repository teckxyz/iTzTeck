// Puerto Rico y la estadidad — generador de la presentación (pptxgenjs)
// Ajustada a la rúbrica POSC 355: letra mínima de 14 pt, tipografía uniforme (Calibri),
// portada completa, introducción con propósito y organización, postura en la conclusión
// y citas/referencias APA 7 con correspondencia exacta.
const pptxgen = require("pptxgenjs");
const path = require("path");
const { REFS, apa, fullText } = require("./refs.js");
const { applyTheme } = require("/root/.claude/skills/synced/82d31fab-af32-464f-95b5-62251846aad6_ca7031fa-2567-4c63-ae5c-6fe906ef7121/pptx/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck.pptx";
const A = (f) => path.join(__dirname, "assets", f);
const FONT = "Calibri";
const MIN = 14;

// ---------- Paleta ----------
const NAVY = "0B1F3A", INK = "13294B", LANE = "0F2444", WHITE = "FFFFFF", PAPER = "F4F6F9";
const G1 = "E3E7ED", G2 = "C9CED6", G3 = "6B7587", G4 = "4A5568", SKY = "9DB7DA", BRASS = "B08D57";
const EST = "2F6DB5", IND = "5B7F6A", LA = BRASS, BLANK = "C9CED6";
const ELA_L = "8A94A6", ELA_D = "C9CED6";

const THEME = {
  name: "Estadidad PR",
  headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1: NAVY, lt1: WHITE, dk2: INK, lt2: PAPER, accent1: EST, accent2: G3, accent3: IND, accent4: BRASS, accent5: G2, accent6: SKY, hlink: EST, folHlink: G4 },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
pres.title = "Puerto Rico y la estadidad: plebiscitos 1967–2024 y el papel del PNP";
pres.subject = "POSC 355 · Presentación oral";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
const CF = "+mn-lt";

// ---------- Diseños ----------
function titlePH(color) {
  return { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.62, w: 12.1, h: 0.8, fontFace: FONT, fontSize: 34, bold: true, color, valign: "top", align: "left", margin: 0 }, text: "" } };
}
const SN = (c) => ({ x: 12.2, y: 6.95, w: 0.55, h: 0.35, fontFace: FONT, fontSize: 14, color: c, align: "right" });
pres.defineSlideMaster({ title: "CLARO", background: { color: WHITE }, objects: [titlePH(NAVY)], slideNumber: SN(G3) });
pres.defineSlideMaster({ title: "OSCURO", background: { color: NAVY }, objects: [titlePH(WHITE)], slideNumber: SN(SKY) });
pres.defineSlideMaster({ title: "PORTADA", background: { color: NAVY }, objects: [] });

// ---------- Utilidades ----------
let currentSection = "";
const CITED = new Set();
function newSlide(master, section) {
  if (section !== currentSection) { pres.addSection({ title: section }); currentSection = section; }
  return pres.addSlide({ masterName: master, sectionTitle: section });
}
function checkSize(o, what) {
  const fs = o.fontSize == null ? MIN : o.fontSize;
  if (fs < MIN) throw new Error(`Letra de ${fs} pt (< ${MIN}) en: ${what}`);
  if (o.fontFace && o.fontFace !== FONT) throw new Error("Tipografía distinta en: " + what);
}
function txt(s, text, o) {
  const opts = Object.assign({ fontFace: FONT, fontSize: MIN, margin: 0, isTextBox: true }, o);
  checkSize(opts, typeof text === "string" ? text.slice(0, 40) : "runs");
  if (Array.isArray(text)) text.forEach((r) => r.options && checkSize(r.options, r.text));
  s.addText(text, opts);
}
function kicker(s, text, dark) {
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.33, w: 0.15, h: 0.15, fill: { color: BRASS }, line: { color: BRASS, width: 0 }, objectName: "Marca papeleta" });
  txt(s, text, { x: 0.88, y: 0.22, w: 11, h: 0.36, bold: true, charSpacing: 2, color: dark ? SKY : G4, objectName: "Antetítulo" });
}
function title(s, text) { s.addText(text, { placeholder: "title" }); }
function rect(s, o, name) { s.addShape(pres.shapes.RECTANGLE, Object.assign({ line: { color: o.fill ? o.fill.color : WHITE, width: 0 } }, o, { objectName: name || "Forma" })); }
function fmt(n) { return n.toLocaleString("en-US"); }
function shadow() { return { type: "outer", color: "000000", opacity: 0.18, blur: 6, offset: 2, angle: 90 }; }
// Línea de fuentes con cita APA; la misma cita se añade a las notas
function cite(s, keys, dark, extra, citeText, y2) {
  keys.forEach((k) => CITED.add(k));
  const c = citeText || apa(keys);
  txt(s, "Fuentes: " + c + (extra ? ". " + extra : "."), { x: 0.6, y: y2 || 6.9, w: 11.5, h: y2 ? 7.35 - y2 : 0.4, color: dark ? SKY : G3, valign: "middle", objectName: "Fuentes" });
  const orig = s.addNotes.bind(s);
  s.addNotes = (t) => orig(t + "\n\nCitas en esta diapositiva (APA 7): " + c);
}
function ficha(s, items, x, y, w, h, dark) {
  const gap = 0.18; const cw = (w - gap * (items.length - 1)) / items.length;
  items.forEach((it, i) => {
    const cx = x + i * (cw + gap);
    rect(s, { x: cx, y, w: cw, h, fill: { color: dark ? INK : PAPER } }, "Ficha " + it[0]);
    txt(s, it[0].toUpperCase(), { x: cx + 0.15, y: y + 0.1, w: cw - 0.3, h: 0.3, bold: true, charSpacing: 1, color: BRASS });
    txt(s, it[1], { x: cx + 0.15, y: y + 0.42, w: cw - 0.3, h: h - 0.5, color: dark ? WHITE : NAVY, valign: "top" });
  });
}
function chartBase() {
  return { catAxisLabelFontFace: CF, valAxisLabelFontFace: CF, dataLabelFontFace: CF, legendFontFace: CF, titleFontFace: CF, catAxisLabelFontSize: 14, valAxisLabelFontSize: 14, dataLabelFontSize: 14, legendFontSize: 14 };
}

// =====================================================================
// 1. PORTADA
// =====================================================================
{
  const s = newSlide("PORTADA", "Portada");
  s.addImage({ path: A("map_lines_white.png"), x: 3.2, y: 4.3, w: 9.9, h: 9.9 * 1139 / 4160, altText: "Mapa de Puerto Rico con sus límites municipales", objectName: "Mapa de Puerto Rico" });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.75, y: 0.75, w: 0.15, h: 0.15, fill: { color: BRASS }, line: { color: BRASS, width: 0 }, objectName: "Marca papeleta" });
  txt(s, "PRESENTACIÓN ORAL  ·  1967–2024", { x: 1.02, y: 0.64, w: 9, h: 0.36, bold: true, charSpacing: 3, color: SKY });
  txt(s, "Puerto Rico y la estadidad", { x: 0.75, y: 1.1, w: 11.8, h: 1.0, fontSize: 54, bold: true, color: WHITE, objectName: "Título" });
  txt(s, "Análisis de los plebiscitos de 1967 a 2024 y el papel histórico del Partido Nuevo Progresista", { x: 0.75, y: 2.15, w: 10.5, h: 0.85, fontSize: 22, italic: true, color: SKY, objectName: "Subtítulo" });
  const info = [["Estudiante", "Nombre y apellidos"], ["Curso", "POSC 355"], ["Profesor", "Jaime Darío Vélez Ramos"], ["Fecha", "Día de mes de 2026"]];
  info.forEach((r, i) => {
    const y = 3.3 + i * 0.5;
    txt(s, r[0].toUpperCase(), { x: 0.75, y, w: 1.75, h: 0.4, bold: true, charSpacing: 2, color: BRASS, valign: "middle" });
    txt(s, r[1], { x: 2.5, y, w: 5.0, h: 0.4, fontSize: 18, bold: i === 1 || i === 2, color: WHITE, valign: "middle", objectName: "Dato portada " + r[0] });
  });
  s.addNotes(
`[0:00–0:45] Buenas tardes. Mi nombre es [nombre], y esta presentación, para el curso POSC 355 con el profesor Jaime Darío Vélez Ramos, examina una pregunta que Puerto Rico ha llevado a las urnas siete veces en 57 años: ¿qué relación política debe tener con Estados Unidos?

El foco está en la estadidad: cuánto apoyo ha recibido en los plebiscitos de 1967 a 2024 y qué papel ha tenido el Partido Nuevo Progresista, el partido que más la ha promovido.

(Antes de presentar: escriba su nombre y la fecha en los campos de la portada.)`);
}

// =====================================================================
// 2. INTRODUCCIÓN: propósito, organización y cronología
// =====================================================================
{
  const s = newSlide("CLARO", "Introducción");
  kicker(s, "INTRODUCCIÓN");
  title(s, "Siete votos, una pregunta: ¿qué ha cambiado?");
  rect(s, { x: 0.6, y: 1.6, w: 6.6, h: 1.55, fill: { color: PAPER } }, "Propósito");
  txt(s, "PROPÓSITO", { x: 0.8, y: 1.7, w: 3, h: 0.3, bold: true, charSpacing: 2, color: BRASS });
  txt(s, "Comparar siete plebiscitos con cifras certificadas y evaluar qué hizo el PNP para promover la estadidad.", { x: 0.8, y: 2.02, w: 6.2, h: 1.05, fontSize: 18, color: NAVY, valign: "top" });
  txt(s, "ORGANIZACIÓN", { x: 7.55, y: 1.6, w: 3, h: 0.3, bold: true, charSpacing: 2, color: BRASS });
  const ag = ["Contexto y cronología", "Los siete plebiscitos", "Comparación de datos", "El PNP y el Congreso", "Conclusión y postura"];
  ag.forEach((a, i) => {
    const col = i < 3 ? 0 : 1, row = i < 3 ? i : i - 3;
    const x = 7.55 + col * 2.65, y = 1.98 + row * 0.4;
    s.addShape(pres.shapes.OVAL, { x, y: y + 0.04, w: 0.3, h: 0.3, fill: { color: NAVY }, line: { color: NAVY, width: 0 }, objectName: "Paso " + (i + 1) });
    txt(s, String(i + 1), { x, y: y + 0.04, w: 0.3, h: 0.3, bold: true, color: WHITE, align: "center", valign: "middle" });
    txt(s, a, { x: x + 0.38, y, w: 2.3, h: 0.38, color: NAVY, valign: "middle" });
  });
  const X0 = 0.9, X1 = 12.5, Y0 = 1960, Y1 = 2026;
  const X = (yr) => X0 + (yr - Y0) / (Y1 - Y0) * (X1 - X0);
  const axisY = 5.05;
  const govs = [[1960, 1969, "PPD"], [1969, 1973, "PNP"], [1973, 1977, "PPD"], [1977, 1985, "PNP"], [1985, 1993, "PPD"], [1993, 2001, "PNP"], [2001, 2009, "PPD"], [2009, 2013, "PNP"], [2013, 2017, "PPD"], [2017, 2026, "PNP"]];
  govs.forEach((g) => rect(s, { x: X(g[0]), y: axisY, w: X(g[1]) - X(g[0]), h: 0.3, fill: { color: g[2] === "PNP" ? EST : G2 } }, "Gobernación " + g[2] + " " + g[0]));
  [1960, 1970, 1980, 1990, 2000, 2010, 2020].forEach((d) => {
    s.addShape(pres.shapes.LINE, { x: X(d), y: axisY + 0.3, w: 0, h: 0.1, line: { color: G3, width: 0.75 }, objectName: "Marca " + d });
    txt(s, String(d), { x: X(d) - 0.4, y: axisY + 0.4, w: 0.8, h: 0.3, color: G3, align: "center" });
  });
  const pl = [[1967, ELA_L, 3.95], [1993, ELA_L, 3.95], [1998, BRASS, 3.95], [2012, EST, 3.95], [2017, EST, 3.45], [2020, EST, 3.95], [2024, EST, 3.45]];
  pl.forEach((p) => {
    const cx = X(p[0] + 0.5);
    s.addShape(pres.shapes.LINE, { x: cx, y: p[2] + 0.6, w: 0, h: axisY - (p[2] + 0.6), line: { color: G3, width: 0.75, dashType: "dash" }, objectName: "Guía " + p[0] });
    s.addShape(pres.shapes.OVAL, { x: cx - 0.12, y: p[2] + 0.42, w: 0.24, h: 0.24, fill: { color: p[1] }, line: { color: WHITE, width: 1.5 }, objectName: "Plebiscito " + p[0] });
    txt(s, String(p[0]), { x: cx - 0.45, y: p[2], w: 0.9, h: 0.38, fontSize: 16, bold: true, color: NAVY, align: "center" });
  });
  const lg = [[EST, "Gobernador del PNP", "r"], [G2, "Gobernador del PPD", "r"], [ELA_L, "Ganó el ELA", "o"], [BRASS, "Ganó «Ninguna»", "o"], [EST, "Ganó estadidad o «Sí»", "o"]];
  let lx = 0.6;
  lg.forEach((l) => {
    if (l[2] === "r") rect(s, { x: lx, y: 5.95, w: 0.22, h: 0.22, fill: { color: l[0] } }, "Clave " + l[1]);
    else s.addShape(pres.shapes.OVAL, { x: lx, y: 5.95, w: 0.22, h: 0.22, fill: { color: l[0] }, line: { color: l[0], width: 0 }, objectName: "Clave " + l[1] });
    const w = 0.25 + l[1].length * 0.085;
    txt(s, l[1], { x: lx + 0.3, y: 5.88, w, h: 0.36, color: G4, valign: "middle" });
    lx += 0.3 + w + 0.2;
  });
  txt(s, "Antecedentes: 1898, Tratado de París · 1917, ciudadanía estadounidense · 1952, Constitución del ELA", { x: 0.6, y: 6.38, w: 12.1, h: 0.38, color: NAVY, italic: true });
  cite(s, ["garrett", "ph-sf"]);
  s.addNotes(
`[0:45–2:30] Comienzo con una cifra que capta el problema: siete consultas en 57 años y ninguna decisión del Congreso.

Contexto: Puerto Rico pasa a Estados Unidos con el Tratado de París de 1898; en 1917 la Ley Jones concede la ciudadanía estadounidense, y en 1952 se aprueba la Constitución del Estado Libre Asociado (Garrett, 2024).

Mi propósito es comparar los siete plebiscitos con cifras certificadas y evaluar qué hizo el PNP para promover la estadidad. La exposición sigue cinco partes: este contexto, los siete plebiscitos uno por uno, una comparación de datos, el papel del PNP y del Congreso, y una conclusión con mi postura.

La cronología lo resume: cada círculo es un plebiscito y su color indica qué opción ganó; la franja muestra el partido de gobierno. Seis de las siete consultas se celebraron bajo gobernadores del PNP; solo la de 1967 se celebró bajo el PPD (Primera Hora, s.f.).`);
}

// =====================================================================
// 3. 1967
// =====================================================================
{
  const s = newSlide("OSCURO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 1  ·  23 DE JULIO DE 1967", true);
  title(s, "1967: gana el ELA y nace el PNP");
  s.addChart(pres.charts.DOUGHNUT, [{ name: "1967", labels: ["ELA", "Estadidad", "Independencia"], values: [425132, 274312, 4248] }], Object.assign(chartBase(), {
    x: 0.45, y: 1.6, w: 3.9, h: 3.7, holeSize: 64, chartColors: [ELA_D, EST, IND], dataBorder: { pt: 1.5, color: NAVY },
    showLegend: false, showValue: false, showPercent: false, showTitle: false, objectName: "Gráfica 1967",
  }));
  txt(s, "60.4%", { x: 1.15, y: 3.0, w: 2.5, h: 0.6, fontSize: 32, bold: true, color: WHITE, align: "center" });
  txt(s, "ELA", { x: 1.15, y: 3.6, w: 2.5, h: 0.32, bold: true, color: SKY, align: "center" });
  const rows = [["ELA", 425132, "60.4%", ELA_D], ["Estadidad", 274312, "39.0%", EST], ["Independencia", 4248, "0.6%", IND]];
  rows.forEach((r, i) => {
    const y = 1.75 + i * 0.85;
    rect(s, { x: 4.5, y: y + 0.08, w: 0.22, h: 0.22, fill: { color: r[3] } }, "Clave " + r[0]);
    txt(s, r[0], { x: 4.85, y, w: 2.0, h: 0.38, fontSize: 18, color: WHITE, bold: true });
    txt(s, fmt(r[1]) + " votos", { x: 4.85, y: y + 0.38, w: 2.2, h: 0.32, color: SKY });
    txt(s, r[2], { x: 6.7, y, w: 1.2, h: 0.45, fontSize: 22, bold: true, color: WHITE, align: "right" });
  });
  txt(s, "Participación: 65.8%", { x: 4.5, y: 4.4, w: 3.4, h: 0.35, color: SKY });
  txt(s, "Base: votos válidos", { x: 4.5, y: 4.75, w: 3.4, h: 0.35, color: SKY });
  rect(s, { x: 8.25, y: 1.6, w: 4.5, h: 3.55, fill: { color: PAPER }, shadow: shadow() }, "Papeleta 1967");
  txt(s, "PAPELETA DE 1967", { x: 8.45, y: 1.7, w: 4.1, h: 0.32, bold: true, charSpacing: 2, color: NAVY });
  txt(s, "Recreación del formato", { x: 8.45, y: 2.02, w: 4.1, h: 0.32, italic: true, color: G3 });
  ["ELA", "Estadidad", "Independencia"].forEach((o, i) => {
    const x = 8.45 + i * 1.4;
    rect(s, { x, y: 2.45, w: 1.3, h: 2.5, fill: { color: WHITE }, line: { color: G2, width: 0.75 } }, "Columna " + o);
    txt(s, o, { x: x + 0.02, y: 2.6, w: 1.26, h: 0.4, bold: true, color: NAVY, align: "center", valign: "middle" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.4, y: 3.55, w: 0.5, h: 0.5, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 }, objectName: "Casilla " + o });
  });
  ficha(s, [
    ["Gobernador", "Roberto Sánchez Vilella (PPD)"],
    ["Protagonistas", "Muñoz Marín (ELA) y Luis A. Ferré (estadidad)"],
    ["Controversia", "Boicot del PER y del PIP"],
    ["Papel del PNP", "Aún no existía: Ferré lo fundó en agosto de 1967"],
  ], 0.6, 5.45, 12.15, 1.3, true);
  cite(s, ["alvarez-c", "garrett", "ph-sf"], true);
  s.addNotes(
`[2:30–3:45] 1967 es la única consulta convocada por un gobierno del Partido Popular. Gobernaba Roberto Sánchez Vilella, y Luis Muñoz Marín encabezó la campaña del ELA.

La papeleta tenía tres alternativas. El ELA obtuvo 425,132 votos, 60.4 % de los votos válidos; la estadidad, 274,312, 39 %; y la independencia, 0.6 %, porque el PIP boicoteó (Garrett, 2024; Primera Hora, s.f.).

El dato clave: el Partido Estadista Republicano también pidió la abstención. Luis A. Ferré rompió con esa línea, organizó Estadistas Unidos para defender la estadidad en la papeleta y, en agosto de 1967, fundó el Partido Nuevo Progresista. En 1968 ganó la gobernación (Álvarez Rivera, s.f.-c). La estadidad perdió la consulta, pero ganó un partido propio.`);
}

// =====================================================================
// 4. 1993
// =====================================================================
{
  const s = newSlide("CLARO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 2  ·  14 DE NOVIEMBRE DE 1993");
  title(s, "1993: 38,030 votos separan al ELA de la estadidad");
  s.addChart(pres.charts.BAR, [{ name: "Votos 1993", labels: ["ELA", "Estadidad", "Independencia"], values: [826326, 788296, 75620] }], Object.assign(chartBase(), {
    x: 0.45, y: 1.55, w: 7.9, h: 3.1, barDir: "bar", barGapWidthPct: 45, chartColors: [ELA_L, EST, IND],
    catAxisOrientation: "maxMin", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, valAxisMaxVal: 1000000,
    catAxisLabelFontSize: 16, catAxisLabelColor: NAVY, catAxisLineShow: false,
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelFontSize: 16, dataLabelColor: NAVY,
    showLegend: false, showTitle: false, objectName: "Gráfica 1993",
  }));
  rect(s, { x: 8.75, y: 1.6, w: 4.0, h: 3.0, fill: { color: PAPER } }, "Panel cifra 1993");
  txt(s, "48.9%", { x: 8.95, y: 1.75, w: 1.8, h: 0.7, fontSize: 36, bold: true, color: G4 });
  txt(s, "ELA", { x: 8.95, y: 2.45, w: 1.8, h: 0.32, bold: true, color: G4 });
  txt(s, "46.6%", { x: 10.8, y: 1.75, w: 1.8, h: 0.7, fontSize: 36, bold: true, color: EST });
  txt(s, "Estadidad", { x: 10.8, y: 2.45, w: 1.8, h: 0.32, bold: true, color: EST });
  txt(s, [
    { text: "Independencia: 4.5%", options: { breakLine: true } },
    { text: "Base: 1,690,242 votos válidos", options: { breakLine: true } },
    { text: "Participación: 73.5%" },
  ], { x: 8.95, y: 3.0, w: 3.7, h: 1.4, fontSize: 16, color: NAVY, valign: "top" });
  const hdr = { bold: true, color: BRASS, fontSize: 14, charSpacing: 1 };
  const row = (a, b) => [{ text: a.toUpperCase(), options: hdr }, { text: b, options: { color: NAVY, fontSize: 16 } }];
  s.addTable([
    row("Gobernador", "Pedro Rosselló (PNP)"),
    row("Base legal", "Ley Núm. 22 de 1993; cada partido definió su fórmula"),
    row("Controversia", "El ELA «culminado» prometía poderes que el Congreso no había aprobado"),
    row("Papel del PNP", "Su gobierno convocó la consulta y el partido hizo campaña por la estadidad"),
  ], { x: 0.6, y: 4.85, w: 12.15, colW: [2.4, 9.75], rowH: 0.48, fontFace: FONT, valign: "middle", margin: [2, 6, 2, 6], border: { type: "solid", pt: 0.75, color: G1 }, fill: { color: WHITE }, objectName: "Ficha 1993" });
  cite(s, ["alvarez-a", "ph-sf"]);
  s.addNotes(
`[3:45–5:00] En 1993 Pedro Rosselló, del PNP, llega a la gobernación y convoca una nueva consulta mediante la Ley 22. Cada partido redactó la definición de su fórmula.

Fue el resultado más apretado: el ELA obtuvo 826,326 votos y la estadidad 788,296. La diferencia fue de 38,030 votos; sobre votos válidos, 48.9 % contra 46.6 %, con 73.5 % de participación (Álvarez Rivera, s.f.-a; Primera Hora, s.f.).

La controversia fue la definición del ELA «culminado» del PPD, que incluía garantías y beneficios que el Congreso nunca había aprobado. Lo comprobado es que el gobierno del PNP organizó la consulta y el partido hizo campaña; no puedo afirmar que esa campaña explique por sí sola el aumento frente a 1967, porque también cambiaron el electorado y la participación.`);
}

// =====================================================================
// 5. 1998
// =====================================================================
{
  const s = newSlide("OSCURO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 3  ·  13 DE DICIEMBRE DE 1998", true);
  title(s, "1998: gana «Ninguna de las anteriores»");
  const cols = [
    ["1", "ELA territorial", 993, "0.1%", ELA_D],
    ["2", "Libre asociación", 4536, "0.3%", LA],
    ["3", "Estadidad", 728157, "46.5%", EST],
    ["4", "Independencia", 39838, "2.5%", IND],
    ["5", "Ninguna de las anteriores", 787900, "50.3%", BRASS],
  ];
  txt(s, "Papeleta de cinco columnas (recreación del formato oficial)", { x: 0.6, y: 1.5, w: 12, h: 0.34, color: SKY });
  cols.forEach((c, i) => {
    const x = 0.6 + i * 2.47, w = 2.27, win = c[0] === "5";
    rect(s, { x, y: 1.95, w, h: 2.85, fill: { color: PAPER }, line: { color: win ? BRASS : PAPER, width: win ? 3 : 0 } }, "Columna " + c[1]);
    txt(s, c[0], { x: x + 0.15, y: 2.02, w: 0.5, h: 0.4, fontSize: 20, bold: true, color: G3 });
    txt(s, c[1], { x: x + 0.15, y: 2.42, w: w - 0.3, h: 0.62, fontSize: 16, bold: true, color: NAVY, valign: "top" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.15, y: 3.12, w: 0.38, h: 0.38, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 }, objectName: "Casilla " + c[1] });
    txt(s, c[3], { x: x + 0.15, y: 3.6, w: w - 0.3, h: 0.6, fontSize: 30, bold: true, color: c[4] === ELA_D ? G4 : c[4] });
    txt(s, fmt(c[2]) + " votos", { x: x + 0.15, y: 4.22, w: w - 0.3, h: 0.34, color: G4 });
  });
  let bx = 0.6; const BW = 12.15, tot = cols.reduce((a, c) => a + c[2], 0);
  cols.forEach((c) => { const w = BW * c[2] / tot; rect(s, { x: bx, y: 4.98, w: Math.max(w, 0.02), h: 0.22, fill: { color: c[4] } }, "Proporción " + c[1]); bx += w; });
  ficha(s, [
    ["Contexto", "La Cámara federal aprobó H.R. 856 por 209–208 (marzo de 1998)"],
    ["Gobierno", "Pedro Rosselló (PNP) · Ley 249-1998 · participación 71.3%"],
    ["Controversia", "El PPD rechazó la definición del ELA y apoyó la quinta columna"],
  ], 0.6, 5.45, 12.15, 1.3, true);
  cite(s, ["alvarez-b", "garrett"], true, "Porcentajes sobre el total de votos");
  s.addNotes(
`[5:00–6:15] En 1998 el impulso vino de Washington: el 4 de marzo, la Cámara de Representantes aprobó el proyecto Young, H.R. 856, por un solo voto, 209 a 208; el Senado nunca lo consideró (Garrett, 2024).

El gobierno de Pedro Rosselló aprobó la Ley 249 y convocó un plebiscito con cinco columnas: ELA territorial, libre asociación, estadidad, independencia y «Ninguna de las anteriores». El PPD rechazó la definición de ELA redactada por la mayoría del PNP y llamó a votar por la quinta columna, que ganó con 50.3 % y 787,900 votos. La estadidad obtuvo 46.5 % y 728,157 votos, con 71.3 % de participación (Álvarez Rivera, s.f.-b).

Lección analítica: el diseño de la papeleta no es neutral.`);
}

// =====================================================================
// 6. 2012
// =====================================================================
{
  const s = newSlide("CLARO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 4  ·  6 DE NOVIEMBRE DE 2012");
  title(s, "2012: dos preguntas y medio millón de blancos");
  s.addImage({ path: A("fortuno_bw.jpg"), x: 0.6, y: 1.6, w: 2.6, h: 3.25, altText: "Retrato oficial de Luis Fortuño", objectName: "Retrato Fortuño" });
  txt(s, "Luis Fortuño (PNP), gobernador 2009–2013. Retrato oficial del Congreso.", { x: 0.6, y: 4.92, w: 2.6, h: 1.05, color: G3, valign: "top" });
  txt(s, "1.ª PREGUNTA  ·  ¿Mantener la condición territorial actual?", { x: 3.6, y: 1.55, w: 9.15, h: 0.34, bold: true, color: NAVY });
  const noW = 9.15 * 0.5397;
  rect(s, { x: 3.6, y: 1.95, w: noW, h: 0.55, fill: { color: INK } }, "Barra No 2012");
  rect(s, { x: 3.6 + noW, y: 1.95, w: 9.15 - noW, h: 0.55, fill: { color: G2 } }, "Barra Sí 2012");
  txt(s, "No  54.0%  ·  970,910", { x: 3.75, y: 1.95, w: 4.6, h: 0.55, fontSize: 16, bold: true, color: WHITE, valign: "middle" });
  txt(s, "Sí  46.0%  ·  828,077", { x: 3.75 + noW, y: 1.95, w: 4.0, h: 0.55, fontSize: 16, bold: true, color: NAVY, valign: "middle" });
  txt(s, "2.ª PREGUNTA  ·  Opción no territorial: depende del denominador", { x: 3.6, y: 2.7, w: 9.15, h: 0.34, bold: true, color: NAVY });
  const L = ["Votos válidos", "Con blancos"];
  s.addChart(pres.charts.BAR, [
    { name: "Estadidad", labels: L, values: [61.16, 44.79] },
    { name: "ELA soberano", labels: L, values: [33.34, 24.42] },
    { name: "Independencia", labels: L, values: [5.49, 4.02] },
    { name: "En blanco", labels: L, values: [0, 26.77] },
  ], Object.assign(chartBase(), {
    x: 3.45, y: 3.0, w: 9.4, h: 2.15, barDir: "bar", barGrouping: "stacked", barGapWidthPct: 35, chartColors: [EST, LA, IND, BLANK],
    catAxisOrientation: "maxMin", valAxisHidden: true, valAxisMaxVal: 100, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    catAxisLabelColor: NAVY, catAxisLineShow: false,
    showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: '[<7]"";0.0"%"', dataLabelColor: WHITE, dataLabelFontBold: true,
    showLegend: true, legendPos: "b", legendColor: NAVY, showTitle: false, objectName: "Gráfica 2012",
  }));
  ficha(s, [
    ["Base legal", "Ley 283-2011, con las elecciones generales"],
    ["Participación", "78.2% de los inscritos"],
    ["Controversia", "El PPD pidió dejar en blanco la 2.ª pregunta"],
    ["Congreso", "$2.5 millones para otra consulta (2014)"],
  ], 3.6, 5.3, 9.15, 1.45, false);
  cite(s, ["garrett", "ph-sf"], false, "Independencia: 5.5% (válidos) y 4.0% (con blancos)");
  s.addNotes(
`[6:15–7:30] En 2012 gobernaba Luis Fortuño, del PNP, y la consulta coincidió con las elecciones generales, bajo la Ley 283 de 2011; por eso la participación fue de 78.2 %, la más alta de la serie.

La papeleta tenía dos preguntas. En la primera, 54 % respondió que no deseaba mantener la condición territorial. En la segunda, la estadidad obtuvo 834,191 votos, el mayor número absoluto de su historia y 61.2 % de los votos válidos (Primera Hora, s.f.).

Pero el PPD pidió dejar en blanco la segunda pregunta y 498,604 electores lo hicieron. Si se cuentan esas papeletas, la estadidad baja a 44.8 %. Ambas cifras son correctas; cambian por el denominador. La respuesta federal fue asignar en 2014 2.5 millones de dólares para una consulta futura cuyas definiciones debía aprobar el Departamento de Justicia (Garrett, 2024).`);
}

// =====================================================================
// 7. 2017
// =====================================================================
{
  const s = newSlide("OSCURO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 5  ·  11 DE JUNIO DE 2017", true);
  title(s, "2017: 97% por la estadidad, con 23% de participación");
  const cs = 0.34, gp = 0.05, wx = 0.6, wy = 1.6;
  for (let r = 0; r < 10; r++) for (let c = 0; c < 10; c++) {
    const on = (9 - r) * 10 + c < 23;
    s.addShape(pres.shapes.RECTANGLE, { x: wx + c * (cs + gp), y: wy + r * (cs + gp), w: cs, h: cs, fill: { color: on ? EST : INK }, line: { color: on ? EST : "2A3F5F", width: 0.5 }, objectName: on ? "Votó" : "No votó" });
  }
  txt(s, "Cada cuadro = 1% de los inscritos. Azul: votaron.", { x: 0.6, y: 5.55, w: 3.9, h: 0.7, color: SKY, valign: "top" });
  txt(s, "97.2%", { x: 4.9, y: 1.5, w: 3.3, h: 0.95, fontSize: 54, bold: true, color: WHITE });
  txt(s, "Estadidad · 508,862 votos", { x: 4.9, y: 2.45, w: 3.6, h: 0.34, bold: true, color: SKY });
  txt(s, "≈23%", { x: 8.9, y: 1.5, w: 3.0, h: 0.95, fontSize: 54, bold: true, color: BRASS });
  txt(s, "Participación", { x: 8.9, y: 2.45, w: 3.4, h: 0.34, bold: true, color: SKY });
  txt(s, "Libre asociación o independencia: 1.5%  ·  Territorio actual: 1.3%", { x: 4.9, y: 2.9, w: 7.85, h: 0.34, color: WHITE });
  const cards = [
    ["Gobierno", "Ricardo Rosselló (PNP). Ley 7-2017, «para la Descolonización Inmediata»"],
    ["Papeleta", "El Departamento de Justicia federal la objetó; se añadió la opción territorial"],
    ["Después", "Boicot del PPD y del PIP. Ley 30-2017: Comisión de Igualdad («Plan Tennessee»)"],
  ];
  cards.forEach((c, i) => {
    const y = 3.45 + i * 1.08;
    rect(s, { x: 4.9, y, w: 7.85, h: 0.95, fill: { color: INK } }, "Tarjeta " + c[0]);
    txt(s, c[0].toUpperCase(), { x: 5.1, y: y + 0.1, w: 1.6, h: 0.34, bold: true, charSpacing: 1, color: BRASS });
    txt(s, c[1], { x: 6.75, y: y + 0.06, w: 5.85, h: 0.83, color: WHITE, valign: "middle" });
  });
  cite(s, ["garrett", "ph-sf", "ph-2017"], true);
  s.addNotes(
`[7:30–8:45] 2017 muestra por qué un porcentaje aislado puede engañar. Ricardo Rosselló, del PNP, firmó la Ley 7, «para la Descolonización Inmediata de Puerto Rico», para usar los fondos federales asignados en 2014.

En abril, el Departamento de Justicia federal objetó la papeleta porque excluía la condición territorial actual; el gobierno añadió esa opción, pero Justicia no certificó el proceso. El PPD y el PIP boicotearon (Garrett, 2024).

Resultado: estadidad 97.2 %, con 508,862 votos (Primera Hora, s.f.). Pero participó alrededor de 23 % de los inscritos: solo 23 de cada 100 electores. En números absolutos fue el voto estadista más bajo desde 1967.

Después, la Ley 30-2017 creó la Comisión de Igualdad o «Plan Tennessee», para reclamar la admisión ante el Congreso (Primera Hora, 2017).`);
}

// =====================================================================
// 8. 2020
// =====================================================================
{
  const s = newSlide("CLARO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 6  ·  3 DE NOVIEMBRE DE 2020");
  title(s, "2020: la primera pregunta de «Sí o No»");
  rect(s, { x: 0.6, y: 1.6, w: 4.9, h: 3.4, fill: { color: PAPER }, shadow: shadow() }, "Papeleta 2020");
  txt(s, "TEXTO DE LA PAPELETA", { x: 0.85, y: 1.72, w: 4.4, h: 0.32, bold: true, charSpacing: 2, color: G4 });
  txt(s, "«¿Debe Puerto Rico ser admitido inmediatamente dentro de la Unión como un Estado?»", { x: 0.85, y: 2.1, w: 4.45, h: 1.5, fontSize: 20, italic: true, color: NAVY, valign: "top", objectName: "Pregunta 2020" });
  [["Sí", 0.85], ["No", 2.55]].forEach((o) => {
    s.addShape(pres.shapes.RECTANGLE, { x: o[1], y: 3.85, w: 0.45, h: 0.45, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 }, objectName: "Casilla " + o[0] });
    txt(s, o[0], { x: o[1] + 0.58, y: 3.85, w: 0.8, h: 0.45, fontSize: 20, bold: true, color: NAVY, valign: "middle" });
  });
  txt(s, "Recreación del formato", { x: 0.85, y: 4.48, w: 4.4, h: 0.34, italic: true, color: G3 });
  const sx = 5.95, sw = 6.8, siW = sw * 0.5252;
  txt(s, "RESULTADO CERTIFICADO", { x: sx, y: 1.6, w: 4, h: 0.32, bold: true, charSpacing: 2, color: BRASS });
  rect(s, { x: sx, y: 2.0, w: siW, h: 1.1, fill: { color: EST } }, "Barra Sí");
  rect(s, { x: sx + siW, y: 2.0, w: sw - siW, h: 1.1, fill: { color: G2 } }, "Barra No");
  txt(s, "Sí 52.5%", { x: sx + 0.18, y: 2.04, w: 3, h: 0.6, fontSize: 30, bold: true, color: WHITE });
  txt(s, "655,505 votos", { x: sx + 0.18, y: 2.65, w: 3, h: 0.34, color: WHITE });
  txt(s, "No 47.5%", { x: sx + siW + 0.18, y: 2.04, w: 3, h: 0.6, fontSize: 30, bold: true, color: NAVY });
  txt(s, "592,671 votos", { x: sx + siW + 0.18, y: 2.65, w: 3, h: 0.34, color: NAVY });
  s.addShape(pres.shapes.LINE, { x: sx + sw / 2, y: 1.9, w: 0, h: 1.35, line: { color: NAVY, width: 1, dashType: "dash" }, objectName: "Línea 50%" });
  txt(s, "50%", { x: sx + sw / 2 - 0.35, y: 3.22, w: 0.7, h: 0.3, color: G4, align: "center" });
  txt(s, [
    { text: "Margen: 62,834 votos (base: votos válidos)", options: { breakLine: true } },
    { text: "Con blancos y nulas, el Sí equivale a 50.8%" },
  ], { x: sx, y: 3.65, w: sw, h: 0.85, fontSize: 16, color: NAVY, valign: "top" });
  ficha(s, [
    ["Gobierno", "Wanda Vázquez (PNP) · Ley 51-2020"],
    ["Participación", "≈54.7%, con las elecciones generales"],
    ["Controversia", "Justicia federal no aprobó la papeleta ni los fondos"],
    ["Después", "Ley 165-2020: petición de estadidad al Congreso"],
  ], 0.6, 5.25, 12.15, 1.5, false);
  cite(s, ["cee-2021", "garrett", "ley165"], false, null, "(Comisión Estatal de Elecciones de Puerto Rico [CEE], 2021; Garrett, 2024; Ley Núm. 165, 2020)");
  s.addNotes(
`[8:45–10:00] En 2020, bajo la gobernadora Wanda Vázquez, del PNP, la Ley 51 planteó por primera vez una pregunta binaria: «¿Debe Puerto Rico ser admitido inmediatamente dentro de la Unión como un Estado?».

El Departamento de Justicia federal no aprobó la papeleta ni desembolsó los fondos; entre otras objeciones, cuestionó la palabra «inmediatamente» (Garrett, 2024). El gobierno siguió adelante con fondos locales.

Resultado certificado: Sí, 655,505 votos, 52.5 %; No, 592,671, 47.5 %; margen de 62,834 votos (Comisión Estatal de Elecciones de Puerto Rico [CEE], 2021). Participó alrededor de 54.7 % de los inscritos. Si se incluyen las papeletas en blanco o nulas, el Sí queda en 50.8 %: mayoría, pero estrecha.

Después, la Ley 165 de 2020 ordenó tramitar la petición de estadidad ante el Congreso (Ley Núm. 165, 2020).`);
}

// =====================================================================
// 9. 2024
// =====================================================================
{
  const s = newSlide("OSCURO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 7  ·  5 DE NOVIEMBRE DE 2024", true);
  title(s, "2024: mayoría de votos válidos, no de papeletas");
  s.addImage({ path: A("pierluisi_bw.jpg"), x: 0.6, y: 1.6, w: 2.3, h: 2.875, altText: "Retrato oficial de Pedro Pierluisi", objectName: "Retrato Pierluisi" });
  txt(s, "Pedro Pierluisi (PNP), gobernador 2021–2025. Retrato oficial del Congreso.", { x: 0.6, y: 4.55, w: 2.3, h: 1.1, color: SKY, valign: "top" });
  const labels = ["Estadidad", "Libre asociación", "Independencia", "En blanco o nulas"];
  const dn = (x, ttl, vals, big) => {
    txt(s, ttl, { x, y: 1.5, w: 4.6, h: 0.34, bold: true, color: SKY, align: "center" });
    s.addChart(pres.charts.DOUGHNUT, [{ name: ttl, labels, values: vals }], Object.assign(chartBase(), {
      x: x + 0.65, y: 1.85, w: 3.3, h: 3.0, holeSize: 64, chartColors: [EST, LA, IND, "53627A"], dataBorder: { pt: 1.5, color: NAVY },
      showLegend: false, showValue: false, showPercent: false, showTitle: false, objectName: "Gráfica 2024 " + ttl,
    }));
    txt(s, big, { x: x + 1.3, y: 2.95, w: 2.0, h: 0.55, fontSize: 30, bold: true, color: WHITE, align: "center" });
    txt(s, "Estadidad", { x: x + 1.3, y: 3.5, w: 2.0, h: 0.32, color: SKY, align: "center" });
  };
  dn(3.15, "Base: votos válidos", [620782, 313259, 125171, 0], "58.6%");
  dn(8.0, "Base: todas las papeletas", [620782, 313259, 125171, 204853], "49.1%");
  const leg = [["Estadidad 620,782", EST], ["Libre asociación 313,259", LA], ["Independencia 125,171", IND], ["Blanco o nulas 204,853", "53627A"]];
  leg.forEach((l, i) => {
    const x = 3.3 + (i % 2) * 4.75, y = i < 2 ? 4.95 : 5.3;
    rect(s, { x, y: y + 0.07, w: 0.2, h: 0.2, fill: { color: l[1] }, line: { color: l[1] === "53627A" ? SKY : l[1], width: 0.5 } }, "Clave " + l[0]);
    txt(s, l[0], { x: x + 0.3, y, w: 3.5, h: 0.34, color: WHITE });
  });
  ficha(s, [
    ["Convocatoria", "OE-2024-016 (Ley 165-2020); validada por el Supremo"],
    ["Papeleta", "Sin opción territorial; el PPD pidió votar en blanco"],
    ["Certificación", "CEE, 17-ene-2025; participación ≈63.6%"],
  ], 0.6, 5.75, 12.15, 1.05, true);
  cite(s, ["cee-2025", "ph-2025", "prsa", "tspr"], true);
  s.addNotes(
`[10:00–11:15] La séptima consulta la convocó el gobernador Pedro Pierluisi, del PNP, mediante la Orden Ejecutiva OE-2024-016, al amparo de la Ley 165 de 2020. El PIP la impugnó y el Tribunal Supremo de Puerto Rico la validó en agosto de 2024 (Tribunal Supremo de Puerto Rico, 2024).

La papeleta reprodujo las tres opciones no territoriales del proyecto federal H.R. 8393: estadidad, independencia y soberanía en libre asociación (Puerto Rico Status Act, 2022). No incluyó el ELA actual, por lo que el PPD pidió votar en blanco.

Resultado certificado el 17 de enero de 2025: estadidad 620,782 votos, 58.6 % de los votos válidos; libre asociación 313,259; independencia 125,171. Durante el conteo se corrigió un intercambio de etiquetas entre libre asociación e independencia (CEE, 2025; Primera Hora, 2025).

El segundo anillo es clave: si se cuentan las cerca de 205,000 papeletas en blanco o nulas, la estadidad queda en 49.1 %. Mayoría de votos válidos, no de papeletas.`);
}

// =====================================================================
// 10. COMPARACIÓN 1
// =====================================================================
{
  const s = newSlide("CLARO", "Comparación");
  kicker(s, "COMPARACIÓN 1  ·  VOTOS Y PORCENTAJES");
  title(s, "Más votos no siempre significa mayor porcentaje");
  const yrs = ["1967", "1993", "1998", "2012", "2017", "2020", "2024"];
  s.addChart(pres.charts.BAR, [{ name: "Votos por la estadidad", labels: yrs, values: [274312, 788296, 728157, 834191, 508862, 655505, 620782] }], Object.assign(chartBase(), {
    x: 0.45, y: 1.5, w: 7.6, h: 5.3, barDir: "col", barGapWidthPct: 35, chartColors: [EST],
    showTitle: true, title: "Votos por la estadidad (cifras certificadas)", titleFontSize: 16, titleColor: NAVY, titleBold: true,
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 950000, valGridLine: { color: "E3E7ED", size: 0.75 }, catGridLine: { style: "none" },
    catAxisLabelFontSize: 16, catAxisLabelColor: NAVY, catAxisLineShow: true, catAxisLineColor: G2,
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelColor: NAVY,
    showLegend: false, objectName: "Gráfica votos estadidad",
  }));
  const H = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontSize: 14, align: "center" } });
  const data = [["1967", "39.0", "38.8", "25.5"], ["1993", "46.6", "46.3", "34.1"], ["1998", "46.6", "46.5", "33.1"], ["2012", "61.2", "44.8", "34.7"], ["2017", "97.2", "≈97", "22.5"], ["2020", "52.5", "50.8", "27.8"], ["2024", "58.6", "49.1", "31.2"]];
  const rows = [[H("Año"), H("% válidos"), H("% papeletas"), H("% inscritos*")]];
  data.forEach((d) => rows.push(d.map((v, j) => ({ text: v, options: { align: j ? "center" : "left", bold: j === 0, color: j === 3 ? EST : NAVY, fontSize: 15, fill: { color: j === 3 ? "EAF0F8" : WHITE } } }))));
  s.addTable(rows, { x: 8.3, y: 1.6, w: 4.45, colW: [0.75, 1.1, 1.3, 1.3], rowH: 0.4, fontFace: FONT, valign: "middle", border: { type: "solid", pt: 0.75, color: G1 }, objectName: "Tabla denominadores" });
  txt(s, "Sobre el electorado, el voto estadista se mueve entre 23% y 35%.", { x: 8.3, y: 4.95, w: 4.45, h: 0.9, fontSize: 18, bold: true, color: NAVY, valign: "top" });
  txt(s, "*Votos por la estadidad ÷ electores inscritos (cálculo propio, aproximado).", { x: 8.3, y: 5.85, w: 4.45, h: 0.75, color: G3, valign: "top" });
  cite(s, ["alvarez-a", "alvarez-b", "cee-2021", "cee-2025", "ph-sf"]);
  s.addNotes(
`[11:15–12:30] Primera comparación. Las columnas muestran los votos absolutos por la estadidad: el máximo fue 2012, con 834,191; el mínimo desde 1967 fue 2017, con 508,862, precisamente el año del 97 %.

La tabla explica la aparente contradicción con tres denominadores: el porcentaje de votos válidos, que es el que suele citarse; el de todas las papeletas, incluidas blancas y nulas, donde 2012 baja a 44.8 % y 2024 a 49.1 %; y una medida que calculé: votos estadistas entre electores inscritos.

Con esa tercera medida, el apoyo explícito a la estadidad se mueve en una banda estrecha, entre 23 % y 35 % del electorado. Es una conclusión descriptiva, no causal: las preguntas, los padrones y la población cambian de una consulta a otra.`);
}

// =====================================================================
// 11. COMPARACIÓN 2 — papeletas y participación
// =====================================================================
{
  const s = newSlide("OSCURO", "Comparación");
  kicker(s, "COMPARACIÓN 2  ·  PAPELETA Y PARTICIPACIÓN", true);
  title(s, "Cada papeleta hizo una pregunta distinta");
  const hy = 1.5;
  const H = (t, x, w) => txt(s, t, { x, y: hy, w, h: 0.32, bold: true, charSpacing: 1, color: BRASS });
  H("AÑO", 0.6, 0.9); H("OPCIONES EN LA PAPELETA", 1.6, 6); H("OPOSICIÓN", 8.35, 1.8); H("PARTICIPACIÓN", 10.2, 2.6);
  const C = { ELA: [ELA_D, NAVY], EST: [EST, WHITE], IND: [IND, WHITE], LA: [LA, WHITE], NIN: [WHITE, NAVY], SN: [SKY, NAVY] };
  const M = [
    ["1967", [["ELA", "ELA"], ["Estadidad", "EST"], ["Independencia", "IND"]], "Boicot", 65.8, "65.8%", false],
    ["1993", [["ELA", "ELA"], ["Estadidad", "EST"], ["Independencia", "IND"]], "—", 73.5, "73.5%", false],
    ["1998", [["ELA terr.", "ELA"], ["Libre asoc.", "LA"], ["Estadidad", "EST"], ["Indep.", "IND"], ["Ninguna", "NIN"]], "—", 71.3, "71.3%", false],
    ["2012", [["P1: ¿territorio?", "SN"], ["P2: Estadidad", "EST"], ["ELA soberano", "LA"], ["Indep.", "IND"]], "Blanco", 78.2, "78.2%", true],
    ["2017", [["Estadidad", "EST"], ["Libre asoc./Indep.", "LA"], ["Territorio", "ELA"]], "Boicot", 23, "≈23%", false],
    ["2020", [["Estadidad: Sí", "EST"], ["No", "ELA"]], "—", 54.7, "≈55%", true],
    ["2024", [["Estadidad", "EST"], ["Independencia", "IND"], ["Libre asociación", "LA"]], "Blanco", 63.6, "≈64%", true],
  ];
  const ry = 1.9, rh = 0.62;
  M.forEach((m, i) => {
    const y = ry + i * rh;
    if (i % 2 === 0) rect(s, { x: 0.5, y: y - 0.04, w: 12.35, h: rh - 0.04, fill: { color: LANE } }, "Fila " + m[0]);
    txt(s, m[0], { x: 0.6, y, w: 0.9, h: 0.5, fontSize: 20, bold: true, color: WHITE, valign: "middle" });
    let cx = 1.6;
    m[1].forEach((ch) => {
      const w = 0.28 + ch[0].length * 0.098;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: cx, y: y + 0.06, w, h: 0.4, rectRadius: 0.08, fill: { color: C[ch[1]][0] }, line: { color: C[ch[1]][0], width: 0 }, objectName: "Opción " + ch[0] });
      txt(s, ch[0], { x: cx, y: y + 0.06, w, h: 0.4, bold: true, color: C[ch[1]][1], align: "center", valign: "middle" });
      cx += w + 0.09;
    });
    txt(s, m[2], { x: 8.35, y, w: 1.7, h: 0.5, color: m[2] === "—" ? G2 : WHITE, valign: "middle" });
    rect(s, { x: 10.2, y: y + 0.12, w: 1.8, h: 0.28, fill: { color: "2A3F5F" } }, "Base participación " + m[0]);
    rect(s, { x: 10.2, y: y + 0.12, w: 1.8 * m[3] / 100, h: 0.28, fill: { color: m[5] ? SKY : BRASS } }, "Participación " + m[0]);
    txt(s, m[4], { x: 12.08, y, w: 0.8, h: 0.5, bold: true, color: WHITE, valign: "middle" });
  });
  rect(s, { x: 0.6, y: 6.33, w: 0.2, h: 0.2, fill: { color: SKY } }, "Clave general");
  txt(s, "Con elecciones generales", { x: 0.9, y: 6.25, w: 3.2, h: 0.36, color: SKY });
  rect(s, { x: 4.2, y: 6.33, w: 0.2, h: 0.2, fill: { color: BRASS } }, "Clave especial");
  txt(s, "Votación especial", { x: 4.5, y: 6.25, w: 2.6, h: 0.36, color: SKY });
  cite(s, ["alvarez-a", "alvarez-b", "cee-2021", "cee-2025", "garrett"], true);
  s.addNotes(
`[12:30–13:45] Segunda comparación: el formato. Cada fila es una consulta y cada etiqueta, una alternativa que apareció en la papeleta.

Tres consultas tuvieron tres opciones clásicas; 1998 tuvo cinco columnas; 2012, dos preguntas; 2020, un Sí o No; y 2024 eliminó la condición actual. Nunca se repitió exactamente la misma pregunta.

La columna de oposición muestra su estrategia: boicot en 1967 y 2017, y voto en blanco promovido por el PPD en 2012 y 2024 (Garrett, 2024). La barra de la derecha es la participación: entre 65 % y 78 % en las consultas con amplia movilización, y apenas 23 % en 2017. Las consultas de 2012, 2020 y 2024 coincidieron con elecciones generales, lo que eleva la participación aunque no necesariamente el interés en la pregunta de estatus.

Conclusión metodológica: comparar porcentajes sin ajustar por estos factores conduce a conclusiones erróneas.`);
}

// =====================================================================
// 12. PNP — argumentos y comunicación
// =====================================================================
{
  const s = newSlide("CLARO", "El PNP");
  kicker(s, "EL PNP  ·  ARGUMENTOS Y COMUNICACIÓN");
  title(s, "Cuatro maneras de explicar la estadidad");
  const eras = [
    ["1967–1976", "Identidad", "«Estado jíbaro»", "Término de Luis A. Ferré", "Estadidad sin renunciar a la cultura puertorriqueña."],
    ["1970–1992", "Igualdad económica", "«La estadidad es para los pobres»", "Romero-Barceló (3.ª ed., 1976)", "Igualdad en fondos y programas federales."],
    ["1993–2008", "Consultas repetidas", "Leyes 22-1993 y 249-1998", "Dos plebiscitos con P. Rosselló", "Llevar el estatus a votación una y otra vez."],
    ["2009–2024", "Mandato y petición", null, null, "Presentar los resultados como mandato ante el Congreso."],
  ];
  const cw = 2.85, gap = 0.25;
  eras.forEach((e, i) => {
    const x = 0.6 + i * (cw + gap);
    txt(s, e[0], { x, y: 1.5, w: cw, h: 0.45, fontSize: 22, bold: true, color: BRASS });
    txt(s, e[1], { x, y: 1.95, w: cw, h: 0.38, fontSize: 18, bold: true, color: NAVY });
    if (e[2]) {
      rect(s, { x, y: 2.45, w: cw, h: 2.3, fill: { color: PAPER }, shadow: shadow() }, "Documento " + e[1]);
      if (i < 2) txt(s, "“", { x: x + 0.15, y: 2.4, w: 0.6, h: 0.7, fontSize: 54, bold: true, color: EST });
      txt(s, e[2], { x: x + 0.2, y: 3.05, w: cw - 0.4, h: 1.0, fontSize: 18, italic: true, bold: true, color: NAVY, valign: "top", objectName: "Cita " + e[1] });
      txt(s, e[3], { x: x + 0.2, y: 4.05, w: cw - 0.4, h: 0.62, color: G4, valign: "top" });
    } else {
      [["fortuno_bw.jpg", "Fortuño"], ["pierluisi_bw.jpg", "Pierluisi"], ["gonzalez_bw.jpg", "González"]].forEach((p, j) => {
        const px = x + j * 0.97;
        s.addImage({ path: A(p[0]), x: px, y: 2.45, w: 0.88, h: 1.1, altText: "Retrato oficial de " + p[1], objectName: "Retrato " + p[1] });
        txt(s, p[1], { x: px - 0.08, y: 3.58, w: 1.04, h: 0.32, color: G4, align: "center" });
      });
      rect(s, { x, y: 3.98, w: cw, h: 0.77, fill: { color: PAPER } }, "Documento Ley 165");
      txt(s, "Ley 165-2020: «Petición de Estadidad»", { x: x + 0.12, y: 3.98, w: cw - 0.24, h: 0.77, italic: true, color: NAVY, valign: "middle" });
    }
    txt(s, e[4], { x, y: 4.9, w: cw, h: 0.8, fontSize: 16, color: NAVY, valign: "top" });
  });
  rect(s, { x: 0.6, y: 5.85, w: 12.15, h: 0.75, fill: { color: "EAF0F8" } }, "Advertencia");
  txt(s, "Advertencia: no hallé evidencia que atribuya un aumento de votos a una campaña específica.", { x: 0.8, y: 5.85, w: 11.8, h: 0.75, fontSize: 16, italic: true, color: NAVY, valign: "middle" });
  cite(s, ["alvarez-a", "alvarez-b", "jibaro", "ley165", "romero"]);
  s.addNotes(
`[13:45–15:15] El PNP ha cambiado la forma de explicar la estadidad. Distingo cuatro etapas.

Primera, Luis A. Ferré y el «Estado jíbaro»: una estadidad en la que la cultura puertorriqueña se mantendría dentro de una sociedad multicultural (Jíbaro, s.f.). Respondía al temor cultural que subrayaba el PPD.

Segunda, Carlos Romero Barceló y el argumento económico, resumido en su libro «La estadidad es para los pobres»: igualdad en fondos y programas federales (Romero-Barceló, 1976).

Tercera, Pedro Rosselló y la estrategia de consultas repetidas: dos plebiscitos en un mismo período de gobierno, en 1993 y 1998 (Álvarez Rivera, s.f.-a, s.f.-b).

Cuarta, de Fortuño a Pierluisi y Jenniffer González: el lenguaje del mandato democrático. La Ley 165 de 2020 trata el resultado como una petición formal de estadidad al Congreso (Ley Núm. 165, 2020).

Advertencia de rigor: no hallé evidencia que atribuya un aumento de votos a una campaña concreta.`);
}

// =====================================================================
// 13. PNP — acciones documentadas (carriles)
// =====================================================================
{
  const s = newSlide("OSCURO", "El PNP");
  kicker(s, "EL PNP  ·  ACCIONES DOCUMENTADAS", true);
  title(s, "Tres frentes: partido, gobierno y Washington");
  const lanes = [["PARTIDO", 1.5, 1.2], ["GOBIERNO DE PR", 2.8, 1.2], ["COMISIONADO RESIDENTE", 4.1, 2.4]];
  lanes.forEach((l, i) => {
    rect(s, { x: 0.5, y: l[1], w: 12.35, h: l[2] - 0.08, fill: { color: i % 2 ? LANE : INK } }, "Carril " + l[0]);
    txt(s, l[0], { x: 0.65, y: l[1] + 0.12, w: 1.9, h: 0.75, bold: true, color: BRASS, valign: "top" });
  });
  const card = (x, y, w, h, yr, t) => {
    rect(s, { x, y, w, h, fill: { color: WHITE } }, "Acción " + yr);
    txt(s, yr, { x: x + 0.1, y: y + 0.05, w: w - 0.2, h: 0.32, bold: true, color: EST });
    txt(s, t, { x: x + 0.1, y: y + 0.37, w: w - 0.2, h: h - 0.42, color: NAVY, valign: "top" });
  };
  [["1967", "Fundación tras el plebiscito"], ["1968", "Ferré gana la gobernación"], ["2012 y 2020", "Campañas por la estadidad y el «Sí»"]]
    .forEach((p, i) => card(2.7 + i * 3.4, 1.58, 3.25, 1.0, p[0], p[1]));
  [["1993 y 1998", "Leyes de plebiscito"], ["2011", "Ley 283"], ["2017", "Leyes 7 y 30"], ["2020", "Leyes 51 y 165"], ["2024", "OE-2024-016"]]
    .forEach((g, i) => card(2.7 + i * 2.04, 2.88, 1.94, 1.0, g[0], g[1]));
  const R = [
    [null, "1993–2001", "Romero Barceló: H.R. 856 aprobado 209–208 (1998)"],
    ["fortuno_bw.jpg", "2005–2009", "Fortuño: H.R. 900, Puerto Rico Democracy Act (2007)"],
    ["pierluisi_bw.jpg", "2009–2017", "Pierluisi: H.R. 2499 aprobado 223–169 (2010)"],
    ["gonzalez_bw.jpg", "2017–2025", "González: H.R. 8393 aprobado 233–191 (2022)"],
  ];
  R.forEach((r, i) => {
    const x = 2.7 + i * 2.55, y = 4.18, w = 2.43, h = 2.17;
    rect(s, { x, y, w, h, fill: { color: WHITE } }, "Comisionado " + r[1]);
    if (r[0]) s.addImage({ path: A(r[0]), x: x + 0.1, y: y + 0.1, w: 0.72, h: 0.9, altText: "Retrato oficial", objectName: "Retrato " + r[1] });
    txt(s, r[1], { x: r[0] ? x + 0.92 : x + 0.1, y: y + 0.1, w: 1.45, h: 0.34, bold: true, color: EST });
    txt(s, r[2], { x: x + 0.1, y: y + 1.08, w: w - 0.2, h: 1.3, color: NAVY, valign: "top" });
  });
  cite(s, ["alvarez-c", "garrett", "ley165", "ph-2017", "prsa", "tspr"], true, null, null, 6.58);
  s.addNotes(
`[15:15–16:45] Esta infografía distingue lo que hizo el PNP como partido de lo que hicieron las instituciones de gobierno.

Primer carril, el partido: su fundación en 1967 y la victoria de Ferré en 1968 (Álvarez Rivera, s.f.-c), y las campañas por la estadidad en 2012 y por el «Sí» en 2020.

Segundo carril, el gobierno de Puerto Rico bajo administraciones del PNP: actos oficiales con fondos públicos. Las leyes de plebiscito de 1993 y 1998, la Ley 283 de 2011, las leyes 7 y 30 de 2017 (Primera Hora, 2017), las leyes 51 y 165 de 2020 (Ley Núm. 165, 2020) y la orden ejecutiva de 2024, validada por el Tribunal Supremo (Tribunal Supremo de Puerto Rico, 2024).

Tercer carril, Washington: los comisionados residentes del PNP. Romero Barceló apoyó el proyecto Young; Fortuño impulsó con José Serrano la Puerto Rico Democracy Act de 2007; Pierluisi fue autor de H.R. 2499, aprobado en 2010; y Jenniffer González fue coautora de la Puerto Rico Status Act, aprobada por la Cámara en 2022 (Garrett, 2024; Puerto Rico Status Act, 2022).`);
}

// =====================================================================
// 14. CONGRESO
// =====================================================================
{
  const s = newSlide("CLARO", "El Congreso");
  kicker(s, "EL CONGRESO DE ESTADOS UNIDOS  ·  LA DECISIÓN FINAL");
  title(s, "La Cámara aprobó tres proyectos; el Senado, ninguno");
  rect(s, { x: 0.6, y: 1.55, w: 3.6, h: 4.15, fill: { color: NAVY } }, "Cita constitucional");
  txt(s, "CONSTITUCIÓN DE EE. UU., ART. IV, SEC. 3", { x: 0.85, y: 1.72, w: 3.1, h: 0.7, bold: true, charSpacing: 1, color: BRASS, valign: "top" });
  txt(s, "«El Congreso podrá admitir nuevos Estados en esta Unión…»", { x: 0.85, y: 2.5, w: 3.1, h: 1.7, fontSize: 22, italic: true, color: WHITE, valign: "top", objectName: "Cita Art. IV" });
  txt(s, "Ningún plebiscito local obliga al Congreso.", { x: 0.85, y: 4.6, w: 3.1, h: 0.9, fontSize: 16, bold: true, color: SKY, valign: "top" });
  const votes = [["1998", "H.R. 856 · Proyecto Young", 209, 208], ["2010", "H.R. 2499 · Democracy Act", 223, 169], ["2022", "H.R. 8393 · Status Act", 233, 191]];
  votes.forEach((v, i) => {
    const y = 1.55 + i * 1.4;
    txt(s, v[0], { x: 4.6, y, w: 1.25, h: 0.55, fontSize: 28, bold: true, color: NAVY });
    txt(s, v[1], { x: 5.9, y: y + 0.05, w: 4.4, h: 0.4, fontSize: 18, bold: true, color: NAVY });
    const BW = 6.85, yw = BW * v[2] / (v[2] + v[3]);
    rect(s, { x: 5.9, y: y + 0.6, w: yw, h: 0.42, fill: { color: EST } }, "A favor " + v[0]);
    rect(s, { x: 5.9 + yw, y: y + 0.6, w: BW - yw, h: 0.42, fill: { color: G2 } }, "En contra " + v[0]);
    txt(s, v[2] + " a favor", { x: 6.0, y: y + 0.6, w: 2.2, h: 0.42, bold: true, color: WHITE, valign: "middle" });
    txt(s, v[3] + " en contra", { x: 5.9 + BW - 2.2, y: y + 0.6, w: 2.1, h: 0.42, bold: true, color: NAVY, valign: "middle", align: "right" });
    txt(s, "Senado: no lo votó", { x: 10.3, y: y + 0.07, w: 2.45, h: 0.36, italic: true, color: BRASS, align: "right" });
  });
  const ms = [["1989–1991", "Proyectos de referéndum no pasan del Senado"], ["2014", "$2.5 millones para una consulta avalada por Justicia"], ["2017 y 2020", "Justicia no aprueba las papeletas de PR"], ["2023", "La Status Act se presenta de nuevo"]];
  ms.forEach((m, i) => {
    const x = 0.6 + i * 3.08;
    rect(s, { x, y: 5.85, w: 2.95, h: 0.95, fill: { color: PAPER } }, "Hito " + m[0]);
    txt(s, m[0], { x: x + 0.12, y: 5.88, w: 2.7, h: 0.32, bold: true, color: EST });
    txt(s, m[1], { x: x + 0.12, y: 6.2, w: 2.75, h: 0.58, color: NAVY, valign: "top" });
  });
  cite(s, ["const", "garrett", "prsa"]);
  s.addNotes(
`[16:45–18:00] Todo este esfuerzo termina en Washington. El artículo IV, sección 3 de la Constitución federal dispone que el Congreso podrá admitir nuevos estados (U.S. Const. art. IV, § 3). Por eso ningún plebiscito local obliga al Congreso.

La Cámara aprobó tres proyectos: el proyecto Young en 1998, por un voto, 209 a 208; la Puerto Rico Democracy Act de Pierluisi en 2010, 223 a 169; y la Puerto Rico Status Act en 2022, 233 a 191, que ofrecía estadidad, independencia o libre asociación (Garrett, 2024; Puerto Rico Status Act, 2022). El pleno del Senado no votó ninguno.

Otros hitos: los proyectos de referéndum de 1989 a 1991 no pasaron del Senado; en 2014 el Congreso asignó 2.5 millones para una consulta avalada por el Departamento de Justicia, que luego no aprobó las papeletas de 2017 ni de 2020; y en 2023 se presentó de nuevo la Status Act (Garrett, 2024).

Lectura objetiva: el PNP ha logrado que la Cámara vote, pero no ha superado el Senado.`);
}

// =====================================================================
// 15. CONCLUSIÓN Y POSTURA
// =====================================================================
{
  const s = newSlide("OSCURO", "Conclusión");
  kicker(s, "ANÁLISIS Y CONCLUSIÓN", true);
  title(s, "Apoyo real, pero sin mayoría clara del electorado");
  const cc = [
    ["834,191", "Máximo de votos estadistas (2012); mínimo moderno en 2017."],
    ["23–35%", "Banda aproximada del voto estadista sobre inscritos."],
    ["7 papeletas", "Opciones, boicots y blancos cambian los porcentajes."],
    ["3 a 0", "Proyectos aprobados en la Cámara; ninguno en el Senado."],
  ];
  txt(s, "HALLAZGOS", { x: 0.6, y: 1.5, w: 5, h: 0.32, bold: true, charSpacing: 2, color: BRASS });
  cc.forEach((c, i) => {
    const y = 1.9 + i * 1.12;
    rect(s, { x: 0.6, y, w: 6.0, h: 1.0, fill: { color: INK } }, "Hallazgo " + (i + 1));
    txt(s, c[0], { x: 0.8, y, w: 2.1, h: 1.0, fontSize: 26, bold: true, color: i === 0 ? SKY : BRASS, valign: "middle" });
    txt(s, c[1], { x: 2.95, y, w: 3.5, h: 1.0, fontSize: 16, color: WHITE, valign: "middle" });
  });
  rect(s, { x: 7.0, y: 1.5, w: 5.75, h: 4.1, fill: { color: WHITE } }, "Postura");
  txt(s, "MI POSTURA", { x: 7.3, y: 1.68, w: 5.2, h: 0.32, bold: true, charSpacing: 2, color: BRASS });
  txt(s, "La estadidad creció desde 1967 y hoy es la opción más votada, pero ningún plebiscito ha demostrado una mayoría clara del electorado. Un resultado concluyente exigiría una papeleta acordada con el Congreso, con todas las opciones y alta participación.", { x: 7.3, y: 2.08, w: 5.2, h: 2.1, fontSize: 18, color: NAVY, valign: "top" });
  txt(s, "Fundamento: en 2024 la estadidad obtuvo 49.1% de todas las papeletas; en 2017 votó ≈23% de los inscritos; el Senado no ha votado ningún proyecto.", { x: 7.3, y: 4.3, w: 5.2, h: 1.2, fontSize: 15, italic: true, color: G4, valign: "top" });
  rect(s, { x: 7.0, y: 5.75, w: 5.75, h: 1.0, fill: { color: INK } }, "Preguntas");
  txt(s, "¿Preguntas?", { x: 7.3, y: 5.75, w: 5.2, h: 1.0, fontSize: 26, bold: true, color: WHITE, valign: "middle" });
  cite(s, ["alvarez-a", "alvarez-b", "cee-2021", "cee-2025", "garrett", "ph-sf"], true);
  s.addNotes(
`[18:00–19:30] Sintetizo cuatro hallazgos.

Primero, el voto estadista absoluto alcanzó su máximo en 2012, con 834,191 votos, y su punto más bajo desde 1967 en 2017, el año del 97 % (Primera Hora, s.f.).

Segundo, medido sobre los electores inscritos, el apoyo explícito a la estadidad se mantiene en una banda de 23 % a 35 %; es un cálculo propio con datos oficiales (Álvarez Rivera, s.f.-a, s.f.-b; CEE, 2021, 2025).

Tercero, no hay dos consultas iguales: opciones, boicots y votos en blanco cambian los porcentajes tanto como las preferencias.

Cuarto, la Cámara federal aprobó tres proyectos; el Senado, ninguno (Garrett, 2024).

Mi postura: la estadidad ha crecido desde 1967 y hoy es la opción individual más votada, pero ningún plebiscito ha demostrado una mayoría clara del electorado. Por eso, un resultado concluyente exigiría una papeleta acordada con el Congreso, que incluya todas las opciones, incluida la actual, y que logre alta participación. Gracias; con gusto respondo preguntas.

PREGUNTAS PROBABLES Y RESPUESTAS BREVES
• ¿Ganó la estadidad en 2024? Sí sobre votos válidos (58.6 %), pero no sobre todas las papeletas (49.1 %), porque la papeleta excluyó el ELA y el PPD pidió votar en blanco.
• ¿Por qué no basta el 97 % de 2017? Porque votó cerca de 23 % de los inscritos tras un boicot; en votos absolutos fue el menor apoyo desde 1967.
• ¿Las campañas del PNP aumentaron el voto? No hay evidencia causal suficiente; el voto absoluto subió de 1967 a 1993, pero también cambiaron el electorado y la participación.
• ¿Qué haría vinculante un plebiscito? Solo una ley del Congreso; la admisión de estados es facultad del Congreso (U.S. Const. art. IV, § 3).`);
}

// =====================================================================
// 16. REFERENCIAS (APA 7)
// =====================================================================
{
  const s = newSlide("CLARO", "Referencias");
  title(s, "Referencias");
  const half = 7;
  [REFS.slice(0, half), REFS.slice(half)].forEach((list, ci) => {
    const runs = [];
    list.forEach((r, k) => {
      const last = k === list.length - 1;
      r.parts.forEach((p) => runs.push({ text: p[0], options: { italic: p[1] } }));
      runs.push({ text: r.url, options: { hyperlink: { url: r.url }, color: EST, breakLine: !last } });
    });
    txt(s, runs, { x: 0.6 + ci * 6.2, y: 1.38, w: 5.95, h: 5.55, color: NAVY, valign: "top", paraSpaceAfter: 4, objectName: "Referencias APA " + (ci + 1) });
  });
  s.addNotes(
`[19:30] Esta es la lista de referencias en formato APA, 7.ª edición, en orden alfabético. Cada fuente citada en las diapositivas aparece aquí y cada referencia se cita al menos una vez. Los enlaces son activos.

Créditos de imágenes: retratos oficiales de Luis Fortuño, Pedro Pierluisi y Jenniffer González-Colón, de la Cámara de Representantes de EE. UU. (dominio público; repositorio unitedstates/images). Mapa de la portada elaborado con los límites municipales del U.S. Census Bureau. Las papeletas mostradas son recreaciones del formato, no reproducciones.

Lista completa:
` + REFS.map(fullText).join("\n"));
}

// ---------- Correspondencia cita ↔ referencia ----------
const uncited = REFS.filter((r) => !CITED.has(r.key)).map((r) => r.key);
if (uncited.length) throw new Error("Referencias sin cita: " + uncited.join(", "));

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  const JSZip = require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  const fs = require("fs");
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  const f = "ppt/slides/slide16.xml";
  let x = await zip.file(f).async("string");
  // los párrafos de los cuadros de referencias: sangría francesa de 0.3 in
  x = x.replace(/(<p:cNvPr id="\d+" name="Referencias APA \d"[\s\S]*?<\/p:sp>)/g, (sp) => sp.replace(/<a:pPr([^>]*?)indent="0" marL="0"/g, '<a:pPr$1indent="-274320" marL="274320"').replace(/<a:pPr(?![^>]*marL)([^>]*)>/g, '<a:pPr marL="274320" indent="-274320"$1>').replace(/<a:p><a:r>/g, '<a:p><a:pPr marL="274320" indent="-274320"/><a:r>'));
  zip.file(f, x);
  // texto residual de las gráficas (no visible) también en la fuente del tema
  for (const k of Object.keys(zip.files).filter((k) => /^ppt\/charts\/chart\d+\.xml$/.test(k))) {
    zip.file(k, (await zip.file(k).async("string")).replace(/<a:latin typeface="Arial"/g, '<a:latin typeface="+mn-lt"'));
  }
  const out = new JSZip(); // copia sin entradas de carpeta
  for (const k of Object.keys(zip.files)) if (!zip.files[k].dir) out.file(k, await zip.file(k).async("uint8array"), { createFolders: false });
  fs.writeFileSync(OUT, await out.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("OK", OUT, "· referencias:", REFS.length, "· todas citadas");
})();
