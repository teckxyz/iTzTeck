// Puerto Rico y la estadidad — generador de la presentación (pptxgenjs)
const pptxgen = require("pptxgenjs");
const path = require("path");
const { applyTheme } = require("/root/.claude/skills/synced/82d31fab-af32-464f-95b5-62251846aad6_ca7031fa-2567-4c63-ae5c-6fe906ef7121/pptx/scripts/apply_theme.js");

const OUT = process.argv[2] || "Puerto_Rico_Estadidad_Plebiscitos_1967-2024.pptx";
const A = (f) => path.join(__dirname, "assets", f);

// ---------- Paleta ----------
const NAVY = "0B1F3A", INK = "13294B", LANE = "0F2444", WHITE = "FFFFFF", PAPER = "F4F6F9";
const G1 = "E3E7ED", G2 = "C9CED6", G3 = "8A94A6", G4 = "4A5568", SKY = "9DB7DA", BRASS = "B08D57";
const EST = "2F6DB5", IND = "5B7F6A", LA = BRASS, BLANK = "C9CED6";
const ELA_L = "8A94A6"; // ELA en fondo claro
const ELA_D = "C9CED6"; // ELA en fondo oscuro

const THEME = {
  name: "Estadidad PR",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: { dk1: NAVY, lt1: WHITE, dk2: INK, lt2: PAPER, accent1: EST, accent2: G3, accent3: IND, accent4: BRASS, accent5: G2, accent6: SKY, hlink: EST, folHlink: G4 },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.title = "Puerto Rico y la estadidad: plebiscitos 1967–2024 y el papel del PNP";
pres.author = "Equipo de investigación";
pres.subject = "Análisis histórico-electoral";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };

const W = 13.333;
const CF = "+mn-lt"; // fuente de gráficas = fuente de cuerpo del tema

// ---------- Diseños (layouts) ----------
function titlePH(color) {
  return { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.68, w: 12.1, h: 0.95, fontFace: "Cambria", fontSize: 32, bold: true, color, valign: "top", align: "left", margin: 0 }, text: "" } };
}
pres.defineSlideMaster({
  title: "CLARO", background: { color: WHITE },
  objects: [titlePH(NAVY)],
  slideNumber: { x: 12.35, y: 7.0, w: 0.4, h: 0.3, fontFace: "Calibri", fontSize: 10, color: G3, align: "right" },
});
pres.defineSlideMaster({
  title: "OSCURO", background: { color: NAVY },
  objects: [titlePH(WHITE)],
  slideNumber: { x: 12.35, y: 7.0, w: 0.4, h: 0.3, fontFace: "Calibri", fontSize: 10, color: SKY, align: "right" },
});
pres.defineSlideMaster({ title: "PORTADA", background: { color: NAVY }, objects: [] });

// ---------- Utilidades ----------
let currentSection = "";
function newSlide(master, section) {
  if (section !== currentSection) { pres.addSection({ title: section }); currentSection = section; }
  return pres.addSlide({ masterName: master, sectionTitle: section });
}
function kicker(s, text, dark) {
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.43, w: 0.13, h: 0.13, fill: { color: BRASS }, line: { color: BRASS, width: 0 }, objectName: "Marca papeleta" });
  s.addText(text, { x: 0.85, y: 0.33, w: 10, h: 0.32, fontFace: "Calibri", fontSize: 12, bold: true, charSpacing: 3, color: dark ? SKY : G4, margin: 0, isTextBox: true, objectName: "Antetítulo" });
}
function title(s, text) { s.addText(text, { placeholder: "title" }); }
function source(s, text, dark) {
  s.addText(text, { x: 0.6, y: 6.98, w: 11.5, h: 0.32, fontFace: "Calibri", fontSize: 10, color: dark ? SKY : G3, margin: 0, valign: "middle", isTextBox: true, objectName: "Fuente" });
}
function txt(s, text, o) { s.addText(text, Object.assign({ fontFace: "Calibri", margin: 0, isTextBox: true }, o)); }
function rect(s, o, name) { s.addShape(pres.shapes.RECTANGLE, Object.assign({ line: { color: o.fill ? o.fill.color : WHITE, width: 0 } }, o, { objectName: name || "Forma" })); }
function fmt(n) { return n.toLocaleString("en-US"); }
function shadow() { return { type: "outer", color: "000000", opacity: 0.18, blur: 6, offset: 2, angle: 90 }; }

// Ficha: celdas etiqueta/valor en una fila
function fichaRow(s, items, x, y, w, h, dark) {
  const gap = 0.18; const cw = (w - gap * (items.length - 1)) / items.length;
  items.forEach((it, i) => {
    const cx = x + i * (cw + gap);
    rect(s, { x: cx, y, w: cw, h, fill: { color: dark ? INK : PAPER } }, "Ficha " + it[0]);
    txt(s, it[0].toUpperCase(), { x: cx + 0.15, y: y + 0.12, w: cw - 0.3, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: dark ? BRASS : BRASS });
    txt(s, it[1], { x: cx + 0.15, y: y + 0.38, w: cw - 0.3, h: h - 0.48, fontSize: 13, color: dark ? WHITE : NAVY, valign: "top" });
  });
}

// =====================================================================
// 1. PORTADA
// =====================================================================
{
  const s = newSlide("PORTADA", "Apertura");
  s.addImage({ path: A("map_lines_white.png"), x: 0.25, y: 3.55, w: 12.85, h: 12.85 * 1139 / 4160, altText: "Mapa de Puerto Rico con sus límites municipales", objectName: "Mapa de Puerto Rico" });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.75, y: 0.86, w: 0.13, h: 0.13, fill: { color: BRASS }, line: { color: BRASS, width: 0 }, objectName: "Marca papeleta" });
  txt(s, "INFORME HISTÓRICO-ELECTORAL  ·  1967–2024", { x: 1.0, y: 0.76, w: 9, h: 0.32, fontSize: 13, bold: true, charSpacing: 4, color: SKY });
  s.addText("Puerto Rico y la estadidad", { x: 0.75, y: 1.2, w: 11.5, h: 1.05, fontFace: "Cambria", fontSize: 54, bold: true, color: WHITE, margin: 0, isTextBox: true, objectName: "Título" });
  s.addText("Análisis de los plebiscitos de 1967 a 2024 y el papel histórico del Partido Nuevo Progresista", { x: 0.75, y: 2.3, w: 9.6, h: 0.85, fontFace: "Cambria", fontSize: 21, italic: true, color: SKY, margin: 0, isTextBox: true, objectName: "Subtítulo" });
  const years = ["1967", "1993", "1998", "2012", "2017", "2020", "2024"];
  years.forEach((y, i) => {
    const x = 0.75 + i * 1.32;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 3.42, w: 0.2, h: 0.2, fill: { type: "none" }, line: { color: BRASS, width: 1.25 }, objectName: "Casilla " + y });
    txt(s, y, { x: x + 0.3, y: 3.33, w: 0.9, h: 0.38, fontSize: 18, bold: true, color: WHITE });
  });
  txt(s, "Cartografía: límites municipales de Puerto Rico (U.S. Census Bureau)", { x: 8.6, y: 7.02, w: 4.4, h: 0.28, fontSize: 10, color: SKY, align: "right" });
  s.addNotes(
`[0:00–1:00] Buenas tardes. Esta presentación examina una pregunta que Puerto Rico ha llevado a las urnas siete veces en 57 años: ¿cuál debe ser su relación política con Estados Unidos?

Vamos a recorrer los plebiscitos de 1967, 1993, 1998, 2012, 2017, 2020 y 2024 con cifras certificadas por la Comisión Estatal de Elecciones. Haremos tres cosas: primero, presentar cada consulta con su contexto, su papeleta y sus resultados; segundo, compararlas con cuidado, porque un 97 % y un 52 % no significan lo mismo cuando cambian la papeleta y la participación; y tercero, documentar qué ha hecho el Partido Nuevo Progresista, el partido que más ha promovido la estadidad, separando sus acciones partidistas de los actos oficiales del gobierno.

Una advertencia metodológica desde el inicio: siempre diremos sobre qué base se calcula cada porcentaje.`);
}

// =====================================================================
// 2. INTRODUCCIÓN + CRONOLOGÍA
// =====================================================================
{
  const s = newSlide("CLARO", "Apertura");
  kicker(s, "INTRODUCCIÓN HISTÓRICA Y CRONOLOGÍA");
  title(s, "Un territorio desde 1898; siete consultas desde 1967");
  // Panel izquierdo: antecedentes
  rect(s, { x: 0.6, y: 1.85, w: 3.45, h: 4.85, fill: { color: PAPER } }, "Panel antecedentes");
  const ms = [["1898", "Tratado de París: EE. UU. adquiere Puerto Rico"], ["1917", "Ley Jones: ciudadanía estadounidense"], ["1952", "Constitución del Estado Libre Asociado (Ley 600 de 1950)"], ["1953", "La ONU retira a PR de su lista de territorios no autónomos"]];
  ms.forEach((m, i) => {
    const y = 2.05 + i * 1.15;
    txt(s, m[0], { x: 0.85, y, w: 1.0, h: 0.42, fontFace: "Cambria", fontSize: 24, bold: true, color: BRASS });
    txt(s, m[1], { x: 0.85, y: y + 0.44, w: 3.0, h: 0.6, fontSize: 13, color: NAVY, valign: "top" });
  });
  // Línea de tiempo 1960–2026
  const X0 = 4.55, X1 = 12.65, Y0 = 1960, Y1 = 2026;
  const X = (yr) => X0 + (yr - Y0) / (Y1 - Y0) * (X1 - X0);
  const axisY = 4.35;
  // franja de gobernadores
  const govs = [[1960, 1969, "PPD"], [1969, 1973, "PNP"], [1973, 1977, "PPD"], [1977, 1985, "PNP"], [1985, 1993, "PPD"], [1993, 2001, "PNP"], [2001, 2009, "PPD"], [2009, 2013, "PNP"], [2013, 2017, "PPD"], [2017, 2026, "PNP"]];
  govs.forEach((g) => rect(s, { x: X(g[0]), y: axisY, w: X(g[1]) - X(g[0]), h: 0.3, fill: { color: g[2] === "PNP" ? EST : G2 } }, "Gobernación " + g[2] + " " + g[0]));
  // décadas
  [1960, 1970, 1980, 1990, 2000, 2010, 2020].forEach((d) => {
    s.addShape(pres.shapes.LINE, { x: X(d), y: axisY + 0.3, w: 0, h: 0.12, line: { color: G3, width: 0.75 }, objectName: "Marca " + d });
    txt(s, String(d), { x: X(d) - 0.35, y: axisY + 0.43, w: 0.7, h: 0.25, fontSize: 10, color: G3, align: "center" });
  });
  // gobernadores PNP (etiquetas)
  const gl = [[1969, 1973, "Ferré"], [1977, 1985, "Romero B."], [1993, 2001, "P. Rosselló"], [2009, 2013, "Fortuño"]];
  gl.forEach((g) => txt(s, g[2], { x: (X(g[0]) + X(g[1])) / 2 - 0.6, y: axisY + 0.72, w: 1.2, h: 0.25, fontSize: 10, color: EST, bold: true, align: "center" }));
  txt(s, "R. Rosselló · Vázquez\nPierluisi · González", { x: X(2016) - 0.2, y: axisY + 0.72, w: 1.75, h: 0.45, fontSize: 10, color: EST, bold: true, align: "right" });
  // plebiscitos
  const pl = [[1967, "ELA", ELA_L, 2.35], [1993, "ELA", ELA_L, 2.35], [1998, "Ninguna", BRASS, 3.2], [2012, "Estadidad*", EST, 2.35], [2017, "Estadidad*", EST, 3.2], [2020, "Sí", EST, 2.35], [2024, "Estadidad*", EST, 3.2]];
  pl.forEach((p) => {
    const cx = X(p[0] + 0.5);
    s.addShape(pres.shapes.LINE, { x: cx, y: p[3] + 0.62, w: 0, h: axisY - (p[3] + 0.62), line: { color: G3, width: 0.75, dashType: "dash" }, objectName: "Guía " + p[0] });
    s.addShape(pres.shapes.OVAL, { x: cx - 0.11, y: p[3] + 0.6, w: 0.22, h: 0.22, fill: { color: p[2] }, line: { color: WHITE, width: 1.5 }, objectName: "Plebiscito " + p[0] });
    txt(s, String(p[0]), { x: cx - 0.5, y: p[3], w: 1.0, h: 0.3, fontSize: 15, bold: true, color: NAVY, align: "center" });
    txt(s, p[1], { x: cx - 0.6, y: p[3] + 0.29, w: 1.2, h: 0.26, fontSize: 11, color: G4, align: "center" });
  });
  // leyenda
  rect(s, { x: 4.6, y: 1.95, w: 0.18, h: 0.18, fill: { color: EST } }, "Leyenda PNP");
  txt(s, "Gobernador del PNP", { x: 4.85, y: 1.92, w: 1.8, h: 0.25, fontSize: 11, color: G4 });
  rect(s, { x: 6.65, y: 1.95, w: 0.18, h: 0.18, fill: { color: G2 } }, "Leyenda PPD");
  txt(s, "Gobernador del PPD", { x: 6.9, y: 1.92, w: 1.8, h: 0.25, fontSize: 11, color: G4 });
  txt(s, "* fórmula ganadora con boicot o voto en blanco de la oposición", { x: 8.75, y: 1.92, w: 4.0, h: 0.25, fontSize: 10, color: G3, italic: true });
  // conclusión
  s.addText("Seis de las siete consultas se celebraron bajo gobernadores del PNP; ninguna obligó al Congreso.", { x: 4.55, y: 5.85, w: 8.2, h: 0.8, fontFace: "Cambria", fontSize: 19, italic: true, color: NAVY, margin: 0, isTextBox: true, valign: "top", objectName: "Conclusión" });
  source(s, "Fuentes: Comisión Estatal de Elecciones (CEE); Ley 600 (1950); Resolución 748 (VIII) de la ONU (1953); National Governors Association (períodos de gobierno).");
  s.addNotes(
`[1:00–2:30] El punto de partida: Puerto Rico pasa a Estados Unidos en 1898 con el Tratado de París. En 1917 la Ley Jones concede la ciudadanía estadounidense. Con la Ley 600 de 1950 y la Constitución de 1952 nace el Estado Libre Asociado, y en 1953 la ONU retira a Puerto Rico de su lista de territorios no autónomos.

La cronología de la derecha resume el resto. Cada círculo es un plebiscito; la franja de abajo muestra qué partido gobernaba. Azul es el PNP; gris, el PPD. El dato descriptivo es claro: la primera consulta, 1967, se celebró bajo un gobernador del PPD; las otras seis, bajo gobernadores del PNP.

También es importante el asterisco: en 2012, 2017 y 2024 la estadidad ganó en consultas donde la oposición promovió el boicot o el voto en blanco. Y ningún resultado fue vinculante: la admisión de un estado es facultad del Congreso.`);
}

// =====================================================================
// 3. 1967
// =====================================================================
{
  const s = newSlide("OSCURO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 1  ·  23 DE JULIO DE 1967", true);
  title(s, "1967: gana el ELA y la estadidad busca un partido");
  s.addChart(pres.charts.DOUGHNUT, [{ name: "1967", labels: ["Estado Libre Asociado", "Estadidad", "Independencia"], values: [425132, 274312, 4248] }], {
    x: 0.55, y: 1.8, w: 4.0, h: 3.75, holeSize: 64, chartColors: [ELA_D, EST, IND], dataBorder: { pt: 1.5, color: NAVY },
    showLegend: false, showValue: false, showPercent: false, showTitle: false, objectName: "Gráfica 1967",
  });
  txt(s, "60.4%", { x: 1.3, y: 3.2, w: 2.5, h: 0.6, fontFace: "Cambria", fontSize: 34, bold: true, color: WHITE, align: "center" });
  txt(s, "ELA", { x: 1.3, y: 3.8, w: 2.5, h: 0.3, fontSize: 14, color: SKY, align: "center", bold: true });
  // resultados
  const rows = [["Estado Libre Asociado", 425132, "60.4%", ELA_D], ["Estadidad", 274312, "39.0%", EST], ["Independencia", 4248, "0.6%", IND]];
  txt(s, "RESULTADO OFICIAL", { x: 4.9, y: 1.95, w: 3.6, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
  rows.forEach((r, i) => {
    const y = 2.3 + i * 0.72;
    rect(s, { x: 4.9, y: y + 0.08, w: 0.2, h: 0.2, fill: { color: r[3] } }, "Clave " + r[0]);
    txt(s, r[0], { x: 5.2, y, w: 2.3, h: 0.35, fontSize: 15, color: WHITE, bold: true });
    txt(s, fmt(r[1]) + " votos", { x: 5.2, y: y + 0.32, w: 2.3, h: 0.28, fontSize: 12, color: SKY });
    txt(s, r[2], { x: 7.45, y, w: 1.0, h: 0.4, fontFace: "Cambria", fontSize: 20, bold: true, color: WHITE, align: "right" });
  });
  txt(s, "Participación: 65.8%\nBase: 703,692 votos válidos", { x: 4.9, y: 4.55, w: 3.6, h: 0.6, fontSize: 12, color: SKY });
  // papeleta (recreación)
  rect(s, { x: 8.95, y: 1.85, w: 3.8, h: 3.35, fill: { color: PAPER }, shadow: shadow() }, "Papeleta 1967");
  txt(s, "PAPELETA · 1967", { x: 9.15, y: 2.0, w: 3.4, h: 0.25, fontSize: 11, bold: true, charSpacing: 2, color: NAVY });
  txt(s, "Recreación del formato, no imagen original", { x: 9.15, y: 2.25, w: 3.4, h: 0.22, fontSize: 10, italic: true, color: G3 });
  ["Estado Libre\nAsociado", "Estadidad", "Independencia"].forEach((o, i) => {
    const x = 9.15 + i * 1.15;
    rect(s, { x, y: 2.6, w: 1.05, h: 2.4, fill: { color: WHITE }, line: { color: G2, width: 0.75 } }, "Columna " + o);
    txt(s, o, { x: x + 0.04, y: 2.7, w: 0.97, h: 0.75, fontSize: 11, bold: true, color: NAVY, align: "center", valign: "middle" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.3, y: 3.9, w: 0.45, h: 0.45, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 }, objectName: "Casilla " + o });
  });
  fichaRow(s, [
    ["Gobernador", "Roberto Sánchez Vilella (PPD)"],
    ["Protagonistas", "Muñoz Marín (ELA) · Luis A. Ferré, Estadistas Unidos"],
    ["Controversia", "El PER y el PIP boicotearon la consulta"],
    ["Relación con el PNP", "Aún no existía: se fundó el 20 de agosto de 1967"],
  ], 0.6, 5.6, 12.15, 1.1, true);
  source(s, "Fuentes: CEE, resultados oficiales de 1967; Ley Núm. 1 de 23 de diciembre de 1966 (Ley de Plebiscito).", true);
  s.addNotes(
`[2:30–3:45] 1967 es la única consulta convocada por un gobierno del Partido Popular. El gobernador era Roberto Sánchez Vilella, y la gran figura de la campaña del Estado Libre Asociado fue Luis Muñoz Marín. Se celebró al amparo de la Ley Núm. 1 de diciembre de 1966, tras el trabajo de la Comisión de Estatus federal-insular de 1964 a 1966.

La papeleta tenía tres alternativas. El ELA obtuvo 425,132 votos, 60.4 % de los votos válidos; la estadidad, 274,312, 39 %; y la independencia apenas 0.6 %, porque el PIP y otros independentistas boicotearon.

El dato clave para nuestra historia: el Partido Estadista Republicano, dirigido por Miguel Ángel García Méndez, también pidió la abstención. Luis A. Ferré rompió con esa línea, organizó el grupo Estadistas Unidos para defender la estadidad en la papeleta y, menos de un mes después, el 20 de agosto de 1967, fundó el Partido Nuevo Progresista. En 1968 Ferré ganó la gobernación.`);
}

// =====================================================================
// 4. 1993
// =====================================================================
{
  const s = newSlide("CLARO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 2  ·  14 DE NOVIEMBRE DE 1993");
  title(s, "1993: 38,030 votos separan al ELA de la estadidad");
  s.addChart(pres.charts.BAR, [{ name: "Votos 1993", labels: ["ELA", "Estadidad", "Independencia"], values: [826326, 788296, 75620] }], {
    x: 0.45, y: 1.8, w: 7.9, h: 3.05, barDir: "bar", barGapWidthPct: 45, chartColors: [ELA_L, EST, IND],
    catAxisOrientation: "maxMin", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    catAxisLabelFontFace: CF, catAxisLabelFontSize: 14, catAxisLabelColor: NAVY, catAxisLineShow: false,
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelFontFace: CF, dataLabelFontSize: 13, dataLabelColor: NAVY,
    showLegend: false, showTitle: false, objectName: "Gráfica 1993",
  });
  // cifra destacada
  rect(s, { x: 8.75, y: 1.9, w: 4.0, h: 2.9, fill: { color: PAPER } }, "Panel cifra 1993");
  txt(s, "48.9%", { x: 9.0, y: 2.05, w: 1.8, h: 0.7, fontFace: "Cambria", fontSize: 36, bold: true, color: G4 });
  txt(s, "ELA", { x: 9.0, y: 2.75, w: 1.8, h: 0.3, fontSize: 13, bold: true, color: G4 });
  txt(s, "46.6%", { x: 10.8, y: 2.05, w: 1.8, h: 0.7, fontFace: "Cambria", fontSize: 36, bold: true, color: EST });
  txt(s, "Estadidad", { x: 10.8, y: 2.75, w: 1.8, h: 0.3, fontSize: 13, bold: true, color: EST });
  txt(s, "Independencia: 4.5%\nBase: 1,690,242 votos válidos\nParticipación: 73.5%", { x: 9.0, y: 3.3, w: 3.6, h: 1.0, fontSize: 13, color: NAVY });
  // ficha como tabla
  const hdr = { bold: true, color: BRASS, fontSize: 10, charSpacing: 2 };
  const row = (a, b) => [{ text: a.toUpperCase(), options: hdr }, { text: b, options: { color: NAVY, fontSize: 13 } }];
  s.addTable([
    row("Gobernador", "Pedro Rosselló (PNP, 1993–2001)"),
    row("Base legal", "Ley Núm. 22 de 4 de julio de 1993: definiciones redactadas por cada partido"),
    row("Controversia", "La definición del ELA «culminado» prometía poderes que el Congreso no había aprobado"),
    row("Relación con el PNP", "El gobierno y la Legislatura del PNP convocaron la consulta; el partido hizo campaña por la estadidad"),
  ], { x: 0.6, y: 5.05, w: 12.15, colW: [2.3, 9.85], rowH: 0.42, fontFace: "Calibri", valign: "middle", margin: [2, 6, 2, 6], border: { type: "solid", pt: 0.75, color: G1 }, fill: { color: WHITE }, objectName: "Ficha 1993" });
  source(s, "Fuentes: CEE, escrutinio oficial 1993; Ley Núm. 22 de 1993; Primera Hora, «Así han sido los resultados de la estadidad en todos los plebiscitos».");
  s.addNotes(
`[3:45–5:00] Pasan 26 años. En 1993 Pedro Rosselló, del PNP, llega a la gobernación y una de sus primeras iniciativas es convocar una nueva consulta mediante la Ley 22 de julio de 1993. Cada partido redactó la definición de su fórmula.

El resultado fue el más apretado de la serie: el ELA obtuvo 826,326 votos y la estadidad 788,296. La diferencia: 38,030 votos. Sobre votos válidos, 48.9 % contra 46.6 %. La participación fue alta: 73.5 %.

La controversia central fue la definición del ELA presentada por el PPD, un ELA «culminado» que incluía garantías de unión permanente, ciudadanía y beneficios fiscales que el Congreso nunca había aprobado. El PNP sostuvo que esa definición no era realista. Lo comprobado es que el gobierno y la Legislatura del PNP organizaron la consulta y que el partido hizo campaña por la estadidad; no podemos afirmar que esa campaña explique por sí sola el aumento frente a 1967, porque también cambió el electorado y participó más gente.`);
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
  txt(s, "PAPELETA DE CINCO COLUMNAS  ·  recreación del formato oficial, no imagen original", { x: 0.6, y: 1.72, w: 12, h: 0.25, fontSize: 10, color: SKY, charSpacing: 1 });
  cols.forEach((c, i) => {
    const x = 0.6 + i * 2.47; const w = 2.27;
    const win = c[0] === "5";
    rect(s, { x, y: 2.05, w, h: 2.75, fill: { color: PAPER }, line: { color: win ? BRASS : PAPER, width: win ? 2.5 : 0 } }, "Columna " + c[1]);
    txt(s, c[0], { x: x + 0.15, y: 2.15, w: 0.5, h: 0.4, fontFace: "Cambria", fontSize: 20, bold: true, color: G3 });
    txt(s, c[1], { x: x + 0.15, y: 2.55, w: w - 0.3, h: 0.62, fontSize: 14, bold: true, color: NAVY, valign: "top" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.15, y: 3.3, w: 0.38, h: 0.38, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 }, objectName: "Casilla " + c[1] });
    txt(s, c[3], { x: x + 0.15, y: 3.78, w: w - 0.3, h: 0.55, fontFace: "Cambria", fontSize: 28, bold: true, color: c[4] === ELA_D ? G4 : c[4] });
    txt(s, fmt(c[2]) + " votos", { x: x + 0.15, y: 4.33, w: w - 0.3, h: 0.3, fontSize: 12, color: G4 });
  });
  // barra proporcional
  let bx = 0.6; const BW = 12.15;
  const tot = cols.reduce((a, c) => a + c[2], 0);
  cols.forEach((c) => { const w = BW * c[2] / tot; rect(s, { x: bx, y: 4.98, w: Math.max(w, 0.02), h: 0.22, fill: { color: c[4] } }, "Proporción " + c[1]); bx += w; });
  fichaRow(s, [
    ["Contexto", "La Cámara federal aprobó H.R. 856 (Young) 209–208 el 4 de marzo de 1998"],
    ["Gobierno", "Pedro Rosselló (PNP) · Ley 249 de 17 de agosto de 1998 · Participación 71.3%"],
    ["Controversia", "El PPD rechazó la definición de ELA redactada por la mayoría PNP y apoyó la quinta columna"],
  ], 0.6, 5.45, 12.15, 1.35, true);
  source(s, "Fuentes: CEE (porcentajes sobre el total de votos); Ley 249-1998; Báez Galib v. Rosselló, 99 TSPR 3 (1999); H.R. 856, 105.º Congreso.", true);
  s.addNotes(
`[5:00–6:15] En 1998 el contexto venía de Washington. El 4 de marzo, la Cámara de Representantes aprobó el proyecto Young, H.R. 856, por un solo voto: 209 a 208. El Senado nunca lo consideró. Con ese impulso, el gobierno de Pedro Rosselló aprobó la Ley 249 y convocó un plebiscito con definiciones redactadas por la mayoría legislativa del PNP.

La papeleta tuvo cinco columnas: ELA territorial, libre asociación, estadidad, independencia y «Ninguna de las anteriores». El PPD consideró que la definición del ELA era una caricatura y llamó a votar por la quinta columna, que ganó con 50.3 % y 787,900 votos. La estadidad obtuvo 46.5 % y 728,157 votos. La participación fue de 71.3 %.

La disputa siguió en los tribunales: en Báez Galib contra Rosselló, de 1999, el Tribunal Supremo de Puerto Rico atendió la publicación oficial de los resultados, incluida la quinta columna. Lección analítica: el diseño de la papeleta no es neutral.`);
}

// =====================================================================
// 6. 2012
// =====================================================================
{
  const s = newSlide("CLARO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 4  ·  6 DE NOVIEMBRE DE 2012");
  title(s, "2012: dos preguntas y medio millón de papeletas en blanco");
  s.addImage({ path: A("fortuno_bw.jpg"), x: 0.6, y: 1.85, w: 2.6, h: 3.25, altText: "Retrato oficial de Luis Fortuño", objectName: "Retrato Fortuño" });
  txt(s, "Luis Fortuño (PNP), gobernador 2009–2013. Retrato oficial del Congreso, c. 2005 (dominio público).", { x: 0.6, y: 5.15, w: 2.6, h: 0.75, fontSize: 10, color: G3, valign: "top" });
  // Pregunta 1
  txt(s, "1.ª PREGUNTA  ·  ¿Debe Puerto Rico mantener su condición territorial actual?", { x: 3.6, y: 1.85, w: 9.15, h: 0.3, fontSize: 13, bold: true, color: NAVY });
  const noW = 9.15 * 0.5397;
  rect(s, { x: 3.6, y: 2.25, w: noW, h: 0.55, fill: { color: INK } }, "Barra No 2012");
  rect(s, { x: 3.6 + noW, y: 2.25, w: 9.15 - noW, h: 0.55, fill: { color: G2 } }, "Barra Sí 2012");
  txt(s, "No  54.0%  ·  970,910", { x: 3.75, y: 2.25, w: 4.5, h: 0.55, fontSize: 14, bold: true, color: WHITE, valign: "middle" });
  txt(s, "Sí  46.0%  ·  828,077", { x: 3.75 + noW, y: 2.25, w: 4.0, h: 0.55, fontSize: 14, bold: true, color: NAVY, valign: "middle" });
  // Pregunta 2
  txt(s, "2.ª PREGUNTA  ·  Opción no territorial preferida: el resultado depende del denominador", { x: 3.6, y: 3.05, w: 9.15, h: 0.3, fontSize: 13, bold: true, color: NAVY });
  s.addChart(pres.charts.BAR, [
    { name: "Estadidad", labels: ["Sobre votos válidos", "Incluye 498,604 en blanco"], values: [61.16, 44.79] },
    { name: "ELA soberano", labels: ["Sobre votos válidos", "Incluye 498,604 en blanco"], values: [33.34, 24.42] },
    { name: "Independencia", labels: ["Sobre votos válidos", "Incluye 498,604 en blanco"], values: [5.49, 4.02] },
    { name: "En blanco", labels: ["Sobre votos válidos", "Incluye 498,604 en blanco"], values: [0, 26.77] },
  ], {
    x: 3.45, y: 3.35, w: 9.4, h: 2.1, barDir: "bar", barGrouping: "stacked", barGapWidthPct: 35, chartColors: [EST, LA, IND, BLANK],
    catAxisOrientation: "maxMin", valAxisHidden: true, valAxisMaxVal: 100, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    catAxisLabelFontFace: CF, catAxisLabelFontSize: 12, catAxisLabelColor: NAVY, catAxisLineShow: false,
    showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: '0.0"%";;;', dataLabelFontFace: CF, dataLabelFontSize: 11, dataLabelColor: WHITE, dataLabelFontBold: true,
    showLegend: true, legendPos: "b", legendFontFace: CF, legendFontSize: 12, legendColor: NAVY, showTitle: false, objectName: "Gráfica 2012",
  });
  fichaRow(s, [
    ["Base legal", "Ley 283-2011, junto a las elecciones generales"],
    ["Participación", "78.2% del electorado inscrito"],
    ["Controversia", "El PPD pidió dejar en blanco la 2.ª pregunta"],
    ["Respuesta federal", "$2.5 millones para otra consulta (P.L. 113-76)"],
  ], 3.6, 5.6, 9.15, 1.25, false);
  source(s, "Fuentes: CEE, certificación 2012 (estadidad 834,191; ELA soberano 454,768; independencia 74,895); Ley 283-2011; Consolidated Appropriations Act, 2014.");
  s.addNotes(
`[6:15–7:30] En 2012 gobernaba Luis Fortuño, del PNP, y la consulta se celebró el mismo día de las elecciones generales, bajo la Ley 283 de 2011. Por eso la participación fue de 78.2 %, la más alta de la serie.

La papeleta tenía dos preguntas. En la primera, 54 % respondió que no deseaba mantener la condición territorial actual. En la segunda, entre las opciones no territoriales, la estadidad obtuvo 834,191 votos: el mayor número absoluto de su historia y 61.2 % de los votos válidos.

Pero el PPD pidió dejar en blanco la segunda pregunta, y casi medio millón de electores, 498,604, lo hizo. Si se cuentan esas papeletas, la estadidad baja a 44.8 %. Ambas cifras son correctas; cambian por el denominador. La misma noche Fortuño perdió la reelección. La respuesta federal fue asignar, en 2014, 2.5 millones de dólares para una consulta futura cuyas definiciones debía aprobar el Departamento de Justicia.`);
}

// =====================================================================
// 7. 2017
// =====================================================================
{
  const s = newSlide("OSCURO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 5  ·  11 DE JUNIO DE 2017", true);
  title(s, "2017: 97% por la estadidad, con 23% de participación");
  // waffle 10x10
  const cs = 0.355, gp = 0.055, wx = 0.6, wy = 1.9;
  for (let r = 0; r < 10; r++) for (let c = 0; c < 10; c++) {
    const idx = (9 - r) * 10 + c; // se llena desde abajo
    const on = idx < 23;
    s.addShape(pres.shapes.RECTANGLE, { x: wx + c * (cs + gp), y: wy + r * (cs + gp), w: cs, h: cs, fill: on ? { color: EST } : { color: INK }, line: { color: on ? EST : "2A3F5F", width: 0.5 }, objectName: on ? "Votó" : "No votó" });
  }
  txt(s, "Cada cuadro = 1% del electorado inscrito (2,260,804). Azul: votaron.", { x: 0.6, y: 6.0, w: 4.1, h: 0.45, fontSize: 10, color: SKY });
  // cifras
  txt(s, "97.2%", { x: 5.2, y: 1.8, w: 3.3, h: 1.0, fontFace: "Cambria", fontSize: 54, bold: true, color: WHITE });
  txt(s, "Estadidad · 508,862 votos", { x: 5.2, y: 2.8, w: 3.4, h: 0.3, fontSize: 14, color: SKY, bold: true });
  txt(s, "≈23%", { x: 8.9, y: 1.8, w: 3.0, h: 1.0, fontFace: "Cambria", fontSize: 54, bold: true, color: BRASS });
  txt(s, "Participación", { x: 8.9, y: 2.8, w: 3.4, h: 0.3, fontSize: 14, color: SKY, bold: true });
  txt(s, "Libre asociación / independencia: 7,981 (1.5%)   ·   Actual estado territorial: 6,821 (1.3%)", { x: 5.2, y: 3.25, w: 7.6, h: 0.3, fontSize: 12, color: WHITE });
  const cards = [
    ["Gobierno", "Ricardo Rosselló (PNP). Ley 7-2017, «Ley para la Descolonización Inmediata de Puerto Rico»"],
    ["Papeleta", "13-abr-2017: el Departamento de Justicia federal objetó la papeleta; se añadió la opción territorial"],
    ["Controversia", "Boicot del PPD, el PIP y otros grupos. Después: Ley 30-2017, Comisión de Igualdad («Plan Tennessee»)"],
  ];
  cards.forEach((c, i) => {
    const y = 3.8 + i * 0.97;
    rect(s, { x: 5.2, y, w: 7.55, h: 0.85, fill: { color: INK } }, "Tarjeta " + c[0]);
    txt(s, c[0].toUpperCase(), { x: 5.4, y: y + 0.12, w: 1.6, h: 0.3, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
    txt(s, c[1], { x: 7.0, y: y + 0.08, w: 5.6, h: 0.7, fontSize: 13, color: WHITE, valign: "middle" });
  });
  source(s, "Fuentes: CEE, Plebiscito para la Descolonización Inmediata 2017; carta de Dana Boente (DOJ) al gobernador, 13-abr-2017; Ley 7-2017; Ley 30-2017.", true);
  s.addNotes(
`[7:30–8:45] 2017 muestra por qué un porcentaje aislado puede engañar. Ricardo Rosselló, del PNP, firmó la Ley 7, titulada «Ley para la Descolonización Inmediata de Puerto Rico», para usar los fondos federales asignados en 2014.

El 13 de abril, el subsecretario de Justicia federal, Dana Boente, objetó la papeleta porque excluía la condición territorial actual. El gobierno añadió esa opción, pero el Departamento de Justicia no certificó el proceso. El PPD, el PIP y otros sectores boicotearon.

Resultado: estadidad 97.2 %, con 508,862 votos. Pero participó alrededor de 23 % del electorado inscrito, como muestra la cuadrícula: solo 23 de cada 100 electores votaron. En números absolutos fue el menor voto estadista desde 1967.

Tras la consulta, el gobierno aprobó la Ley 30-2017, la Comisión de Igualdad o «Plan Tennessee», para designar una delegación que reclamara la admisión ante el Congreso.`);
}

// =====================================================================
// 8. 2020
// =====================================================================
{
  const s = newSlide("CLARO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 6  ·  3 DE NOVIEMBRE DE 2020");
  title(s, "2020: la primera pregunta de «Sí o No» a la estadidad");
  // tarjeta de la pregunta
  rect(s, { x: 0.6, y: 1.9, w: 4.9, h: 3.1, fill: { color: PAPER }, shadow: shadow() }, "Papeleta 2020");
  txt(s, "PAPELETA · 2020  ·  texto de la pregunta", { x: 0.85, y: 2.05, w: 4.4, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: G4 });
  s.addText("«¿Debe Puerto Rico ser admitido inmediatamente dentro de la Unión como un Estado?»", { x: 0.85, y: 2.4, w: 4.45, h: 1.5, fontFace: "Cambria", fontSize: 19, italic: true, color: NAVY, margin: 0, isTextBox: true, valign: "top", objectName: "Pregunta 2020" });
  [["Sí", 0.85], ["No", 2.55]].forEach((o) => {
    s.addShape(pres.shapes.RECTANGLE, { x: o[1], y: 4.25, w: 0.42, h: 0.42, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 }, objectName: "Casilla " + o[0] });
    txt(s, o[0], { x: o[1] + 0.55, y: 4.25, w: 0.8, h: 0.42, fontSize: 18, bold: true, color: NAVY, valign: "middle" });
  });
  txt(s, "Recreación tipográfica; no es imagen original.", { x: 0.85, y: 4.72, w: 4.4, h: 0.22, fontSize: 10, italic: true, color: G3 });
  // barra dividida
  const sx = 5.95, sw = 6.8, siW = sw * 0.5252;
  txt(s, "RESULTADO CERTIFICADO", { x: sx, y: 1.9, w: 4, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
  rect(s, { x: sx, y: 2.25, w: siW, h: 1.05, fill: { color: EST } }, "Barra Sí");
  rect(s, { x: sx + siW, y: 2.25, w: sw - siW, h: 1.05, fill: { color: G2 } }, "Barra No");
  txt(s, "Sí 52.5%", { x: sx + 0.18, y: 2.3, w: 3, h: 0.6, fontFace: "Cambria", fontSize: 28, bold: true, color: WHITE });
  txt(s, "655,505 votos", { x: sx + 0.18, y: 2.88, w: 3, h: 0.3, fontSize: 13, color: WHITE });
  txt(s, "No 47.5%", { x: sx + siW + 0.18, y: 2.3, w: 3, h: 0.6, fontFace: "Cambria", fontSize: 28, bold: true, color: NAVY });
  txt(s, "592,671 votos", { x: sx + siW + 0.18, y: 2.88, w: 3, h: 0.3, fontSize: 13, color: NAVY });
  s.addShape(pres.shapes.LINE, { x: sx + sw / 2, y: 2.12, w: 0, h: 1.3, line: { color: NAVY, width: 1, dashType: "dash" }, objectName: "Línea 50%" });
  txt(s, "50%", { x: sx + sw / 2 - 0.3, y: 3.42, w: 0.6, h: 0.22, fontSize: 10, color: G4, align: "center" });
  txt(s, "Margen: 62,834 votos · Base: 1,248,176 votos válidos\nCon 40,959 papeletas en blanco o nulas, el Sí equivale a 50.8%", { x: sx, y: 3.75, w: sw, h: 0.65, fontSize: 13, color: NAVY });
  fichaRow(s, [
    ["Gobierno", "Wanda Vázquez (PNP) · Ley 51-2020"],
    ["Participación", "≈54.7%, junto a las elecciones generales"],
    ["Controversia", "El DOJ no aprobó papeleta ni fondos (jul-2020): objetó «inmediatamente»"],
    ["Después", "Leyes 165 y 167 de 2020: petición y delegación ante el Congreso"],
  ], 0.6, 5.35, 12.15, 1.4, false);
  source(s, "Fuentes: CEE, Certificación Final Enmendada del Plebiscito 2020 (feb-2021); Ley 51-2020; carta de Jeffrey Rosen (DOJ) a la CEE, julio de 2020.");
  s.addNotes(
`[8:45–10:00] En 2020, bajo la gobernadora Wanda Vázquez, del PNP, la Ley 51 planteó por primera vez una pregunta binaria: «¿Debe Puerto Rico ser admitido inmediatamente dentro de la Unión como un Estado?».

El Departamento de Justicia federal, en carta de Jeffrey Rosen de julio de 2020, no aprobó la papeleta ni desembolsó los fondos; entre otras objeciones, cuestionó la palabra «inmediatamente», porque podía hacer creer que el Sí produciría la estadidad automáticamente. El gobierno siguió adelante con fondos locales.

Resultado certificado: Sí 655,505 votos, 52.5 %; No 592,671, 47.5 %. Margen: 62,834 votos. Como se votó junto a las elecciones generales, participó alrededor de 54.7 % de los inscritos. Si se incluyen las papeletas en blanco o nulas, el Sí queda en 50.8 %: sigue siendo mayoría, pero estrecha.

Tras el resultado, la Legislatura aprobó la Ley 165, para implementar la petición de estadidad, y la Ley 167, que creó una delegación congresional electa.`);
}

// =====================================================================
// 9. 2024
// =====================================================================
{
  const s = newSlide("OSCURO", "Los siete plebiscitos");
  kicker(s, "PLEBISCITO 7  ·  5 DE NOVIEMBRE DE 2024", true);
  title(s, "2024: mayoría de votos válidos, pero no de papeletas");
  s.addImage({ path: A("pierluisi_bw.jpg"), x: 0.6, y: 1.85, w: 2.4, h: 3.0, altText: "Retrato oficial de Pedro Pierluisi", objectName: "Retrato Pierluisi" });
  txt(s, "Pedro Pierluisi (PNP), gobernador 2021–2025. Retrato oficial del Congreso, como Comisionado Residente (dominio público).", { x: 0.6, y: 4.9, w: 2.4, h: 0.85, fontSize: 10, color: SKY, valign: "top" });
  const labels = ["Estadidad", "Libre asociación", "Independencia", "En blanco o nulas"];
  const dn = (x, ttl, vals, big) => {
    txt(s, ttl, { x, y: 1.8, w: 4.4, h: 0.3, fontSize: 12, bold: true, color: SKY, align: "center" });
    s.addChart(pres.charts.DOUGHNUT, [{ name: ttl, labels, values: vals }], {
      x: x + 0.45, y: 2.1, w: 3.5, h: 3.15, holeSize: 64, chartColors: [EST, LA, IND, "53627A"], dataBorder: { pt: 1.5, color: NAVY },
      showLegend: false, showValue: false, showPercent: false, showTitle: false, objectName: "Gráfica 2024 " + ttl,
    });
    txt(s, big, { x: x + 1.2, y: 3.35, w: 2.0, h: 0.6, fontFace: "Cambria", fontSize: 30, bold: true, color: WHITE, align: "center" });
    txt(s, "Estadidad", { x: x + 1.2, y: 3.92, w: 2.0, h: 0.28, fontSize: 12, color: SKY, align: "center" });
  };
  dn(3.3, "Base: 1,059,212 votos válidos", [620782, 313259, 125171, 0], "58.6%");
  dn(7.95, "Base: 1,264,065 papeletas (incluye blancas y nulas)", [620782, 313259, 125171, 204853], "49.1%");
  // leyenda con cifras
  const leg = [["Estadidad 620,782", EST], ["Libre asociación 313,259", LA], ["Independencia 125,171", IND], ["Blanco o nulas 204,853", "53627A"]];
  leg.forEach((l, i) => {
    const x = 3.4 + i * 2.35;
    rect(s, { x, y: 5.33, w: 0.18, h: 0.18, fill: { color: l[1] }, line: { color: l[1] === "53627A" ? SKY : l[1], width: 0.5 } }, "Clave " + l[0]);
    txt(s, l[0], { x: x + 0.25, y: 5.28, w: 2.1, h: 0.28, fontSize: 12, color: WHITE });
  });
  fichaRow(s, [
    ["Convocatoria", "OE-2024-016, bajo la Ley 165-2020; validada por el Supremo de PR"],
    ["Papeleta", "Sin opción territorial (modelo H.R. 8393); el PPD pidió votar en blanco"],
    ["Certificación", "CEE: 17-ene-2025, tras corregir etiquetas · Part. ≈63.6%"],
  ], 3.3, 5.75, 9.45, 1.1, true);
  source(s, "Fuentes: CEE, resultados certificados del Plebiscito 2024 (17-ene-2025); OE-2024-016; 2024 TSPR 95; Puerto Rico Report; Primera Hora.", true);
  s.addNotes(
`[10:00–11:15] La séptima consulta fue convocada por el gobernador Pedro Pierluisi, del PNP, mediante la Orden Ejecutiva OE-2024-016, al amparo de la Ley 165 de 2020. El PIP impugnó la orden, y el Tribunal Supremo de Puerto Rico la validó el 28 de agosto de 2024.

La papeleta reprodujo las tres opciones no territoriales del proyecto federal H.R. 8393: estadidad, independencia y soberanía en libre asociación. No incluyó el ELA actual, por lo que el PPD pidió votar en blanco.

Resultado certificado el 17 de enero de 2025: estadidad 620,782 votos, 58.6 % de los votos válidos; libre asociación 313,259, 29.6 %; independencia 125,171, 11.8 %. Durante el conteo se detectó que las máquinas habían intercambiado las etiquetas de libre asociación e independencia; la certificación final lo corrigió.

Ahora miren el segundo anillo: si se cuentan las cerca de 205,000 papeletas en blanco o nulas, la estadidad queda en 49.1 %. Mayoría de votos válidos, no mayoría de papeletas. La participación general rondó 63.6 %.`);
}

// =====================================================================
// 10. COMPARACIÓN 1
// =====================================================================
{
  const s = newSlide("CLARO", "Comparación");
  kicker(s, "COMPARACIÓN 1  ·  VOTOS ABSOLUTOS Y PORCENTAJES");
  title(s, "Más votos no siempre significa mayor porcentaje");
  const yrs = ["1967", "1993", "1998", "2012", "2017", "2020", "2024"];
  const votes = [274312, 788296, 728157, 834191, 508862, 655505, 620782];
  s.addChart(pres.charts.BAR, [{ name: "Votos por la estadidad", labels: yrs, values: votes }], {
    x: 0.45, y: 1.75, w: 7.5, h: 4.75, barDir: "col", barGapWidthPct: 40, chartColors: [EST],
    showTitle: true, title: "Votos por la estadidad, cifras certificadas", titleFontFace: CF, titleFontSize: 14, titleColor: NAVY, titleBold: true,
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 950000, valGridLine: { color: "E3E7ED", size: 0.75 }, catGridLine: { style: "none" },
    catAxisLabelFontFace: CF, catAxisLabelFontSize: 13, catAxisLabelColor: NAVY, catAxisLineShow: true, catAxisLineColor: G2,
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelFontFace: CF, dataLabelFontSize: 12, dataLabelColor: NAVY,
    showLegend: false, objectName: "Gráfica votos estadidad",
  });
  // tabla de denominadores
  const H = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontSize: 11, align: "center" } });
  const data = [
    ["1967", "39.0", "38.8", "25.5"], ["1993", "46.6", "46.3", "34.1"], ["1998", "46.6", "46.5", "33.1"],
    ["2012", "61.2", "44.8", "34.7"], ["2017", "97.2", "≈97", "22.5"], ["2020", "52.5", "50.8", "27.8"], ["2024", "58.6", "49.1", "31.2"],
  ];
  const rows = [[H("Año"), H("% votos válidos"), H("% papeletas"), H("% inscritos*")]];
  data.forEach((d) => rows.push(d.map((v, j) => ({ text: v, options: { align: j ? "center" : "left", bold: j === 0, color: (j === 3) ? EST : NAVY, fontSize: 13, fill: { color: j === 3 ? "EAF0F8" : WHITE } } }))));
  s.addTable(rows, { x: 8.35, y: 1.8, w: 4.4, colW: [0.8, 1.3, 1.1, 1.2], rowH: 0.38, fontFace: "Calibri", valign: "middle", border: { type: "solid", pt: 0.75, color: G1 }, objectName: "Tabla denominadores" });
  s.addText("Sobre todo el electorado, el voto estadista se ha movido entre 23% y 35%.", { x: 8.35, y: 5.0, w: 4.4, h: 0.85, fontFace: "Cambria", fontSize: 17, italic: true, color: NAVY, margin: 0, isTextBox: true, valign: "top", objectName: "Lectura" });
  txt(s, "*Votos estadistas ÷ electores inscritos; cálculo propio y aproximado. Las preguntas no son equivalentes entre consultas.", { x: 8.35, y: 5.9, w: 4.4, h: 0.6, fontSize: 10, color: G3, valign: "top" });
  source(s, "Fuentes: CEE (certificaciones de cada consulta). Participación e inscritos según CEE; los porcentajes de 1998 usan el total de votos emitidos.");
  s.addNotes(
`[11:15–12:30] Primera comparación. Las columnas muestran los votos absolutos por la estadidad. El máximo fue 2012, con 834,191. El mínimo desde 1967 fue 2017, con 508,862, precisamente el año del 97 %.

La tabla explica la aparente contradicción con tres denominadores. Primero, el porcentaje de votos válidos, que es el que suele citarse. Segundo, el porcentaje de todas las papeletas, incluidas blancas y nulas: ahí 2012 baja a 44.8 % y 2024 a 49.1 %. Tercero, una medida aproximada que calculamos: votos estadistas dividido entre electores inscritos.

Con esa tercera medida, el apoyo explícito a la estadidad se mueve en una banda estrecha: entre 23 % y 35 % del electorado. Es una conclusión descriptiva, no causal: la medida mezcla consultas con preguntas distintas, padrones distintos y, en 2024, un registro electoral depurado y una población menor por la emigración.`);
}

// =====================================================================
// 11. COMPARACIÓN 2 — papeletas y participación
// =====================================================================
{
  const s = newSlide("OSCURO", "Comparación");
  kicker(s, "COMPARACIÓN 2  ·  FORMATO DE PAPELETA Y PARTICIPACIÓN", true);
  title(s, "Cada papeleta hizo una pregunta distinta");
  const hy = 1.78;
  txt(s, "AÑO", { x: 0.6, y: hy, w: 0.9, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
  txt(s, "OPCIONES EN LA PAPELETA", { x: 1.6, y: hy, w: 6, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
  txt(s, "BOICOT O BLANCO", { x: 8.45, y: hy, w: 1.8, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
  txt(s, "PARTICIPACIÓN", { x: 10.15, y: hy, w: 2.6, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
  const C = { ELA: [ELA_D, NAVY], EST: [EST, WHITE], IND: [IND, WHITE], LA: [LA, WHITE], NIN: [WHITE, NAVY], SN: [SKY, NAVY] };
  const M = [
    ["1967", [["ELA", "ELA"], ["Estadidad", "EST"], ["Independencia", "IND"]], "PER y PIP", 65.8, false],
    ["1993", [["ELA", "ELA"], ["Estadidad", "EST"], ["Independencia", "IND"]], "—", 73.5, false],
    ["1998", [["ELA territorial", "ELA"], ["Libre asoc.", "LA"], ["Estadidad", "EST"], ["Independencia", "IND"], ["Ninguna", "NIN"]], "—", 71.3, false],
    ["2012", [["P1: ¿territorio? Sí/No", "SN"], ["P2: Estadidad", "EST"], ["ELA soberano", "LA"], ["Independencia", "IND"]], "Blanco (PPD)", 78.2, true],
    ["2017", [["Estadidad", "EST"], ["Libre asoc./Indep.", "LA"], ["Territorio actual", "ELA"]], "PPD y PIP", 23.0, false],
    ["2020", [["Estadidad: Sí", "EST"], ["No", "ELA"]], "—", 54.7, true],
    ["2024", [["Estadidad", "EST"], ["Independencia", "IND"], ["Libre asociación", "LA"]], "Blanco (PPD)", 63.6, true],
  ];
  const ry = 2.12, rh = 0.62;
  M.forEach((m, i) => {
    const y = ry + i * rh;
    if (i % 2 === 0) rect(s, { x: 0.5, y: y - 0.04, w: 12.35, h: rh - 0.04, fill: { color: LANE } }, "Fila " + m[0]);
    txt(s, m[0], { x: 0.6, y, w: 0.9, h: 0.5, fontFace: "Cambria", fontSize: 18, bold: true, color: WHITE, valign: "middle" });
    let cx = 1.6;
    m[1].forEach((ch) => {
      const w = 0.3 + ch[0].length * 0.083;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: cx, y: y + 0.08, w, h: 0.36, rectRadius: 0.08, fill: { color: C[ch[1]][0] }, line: { color: C[ch[1]][0], width: 0 }, objectName: "Opción " + ch[0] });
      txt(s, ch[0], { x: cx, y: y + 0.08, w, h: 0.36, fontSize: 11, bold: true, color: C[ch[1]][1], align: "center", valign: "middle" });
      cx += w + 0.1;
    });
    txt(s, m[2], { x: 8.45, y, w: 1.65, h: 0.5, fontSize: 12, color: m[2] === "—" ? G3 : WHITE, valign: "middle" });
    const bw = 2.0 * m[3] / 100;
    rect(s, { x: 10.15, y: y + 0.13, w: 2.0, h: 0.26, fill: { color: "2A3F5F" } }, "Base participación " + m[0]);
    rect(s, { x: 10.15, y: y + 0.13, w: bw, h: 0.26, fill: { color: m[4] ? SKY : BRASS } }, "Participación " + m[0]);
    txt(s, (m[0] === "2017" ? "≈23" : m[0] === "2020" ? "≈54.7" : m[0] === "2024" ? "≈63.6" : String(m[3])) + "%", { x: 12.2, y, w: 0.65, h: 0.5, fontSize: 12, bold: true, color: WHITE, valign: "middle" });
  });
  rect(s, { x: 10.15, y: 6.55, w: 0.16, h: 0.16, fill: { color: SKY } }, "Clave general");
  txt(s, "junto a elecciones generales", { x: 10.38, y: 6.5, w: 2.4, h: 0.25, fontSize: 10, color: SKY });
  rect(s, { x: 10.15, y: 6.8, w: 0.16, h: 0.16, fill: { color: BRASS } }, "Clave especial");
  txt(s, "votación especial", { x: 10.38, y: 6.75, w: 2.4, h: 0.25, fontSize: 10, color: SKY });
  source(s, "Fuentes: CEE; leyes habilitadoras de cada consulta. Participación sobre electores inscritos.", true);
  s.addNotes(
`[12:30–13:45] Segunda comparación: el formato. Cada fila es una consulta y cada etiqueta, una alternativa que realmente apareció en la papeleta.

Tres consultas tuvieron tres opciones clásicas; 1998 tuvo cinco columnas; 2012, dos preguntas; 2020, un Sí o No; y 2024 eliminó la condición actual. Es decir, nunca se repitió exactamente la misma pregunta dos veces seguidas.

La columna central muestra la estrategia de la oposición: boicot en 1967 y 2017, voto en blanco promovido por el PPD en 2012 y 2024. Y la barra de la derecha, la participación: entre 65 % y 78 % en las consultas con amplia movilización, y apenas 23 % en 2017. Las consultas de 2012, 2020 y 2024 coincidieron con elecciones generales, lo que eleva la participación aunque no necesariamente el interés en la pregunta de estatus.

Conclusión metodológica: comparar porcentajes entre consultas sin ajustar por estos tres factores conduce a conclusiones falsas.`);
}

// =====================================================================
// 12. PNP — argumentos y comunicación
// =====================================================================
{
  const s = newSlide("CLARO", "El PNP");
  kicker(s, "EL PNP  ·  ARGUMENTOS Y COMUNICACIÓN, 1967–2024");
  title(s, "Cuatro maneras de explicar la estadidad");
  const eras = [
    ["1967–1976", "Estadidad jíbara", "«Estadidad jíbara»", "Concepto asociado a Luis A. Ferré", "Ferré: integración sin renunciar al idioma ni a la cultura."],
    ["1973–1992", "Igualdad económica", "«La estadidad es para los pobres»", "Libro de Carlos Romero Barceló, 1973", "Romero Barceló: fondos federales y paridad económica."],
    ["1993–2008", "Igualdad ciudadana", "Ley Núm. 1 de 1993", "Español e inglés, idiomas oficiales", "P. Rosselló: derechos plenos y voto presidencial."],
    ["2009–2024", "Descolonización y mandato", null, null, "Los resultados se presentan como mandato ante el Congreso."],
  ];
  const cw = 2.85, gap = 0.25;
  eras.forEach((e, i) => {
    const x = 0.6 + i * (cw + gap);
    txt(s, e[0], { x, y: 1.85, w: cw, h: 0.45, fontFace: "Cambria", fontSize: 22, bold: true, color: BRASS });
    txt(s, e[1], { x, y: 2.3, w: cw, h: 0.4, fontSize: 16, bold: true, color: NAVY });
    if (e[2]) {
      rect(s, { x, y: 2.85, w: cw, h: 2.15, fill: { color: PAPER }, shadow: shadow() }, "Documento " + e[1]);
      if (i < 2) txt(s, "“", { x: x + 0.15, y: 2.8, w: 0.6, h: 0.75, fontFace: "Cambria", fontSize: 54, bold: true, color: EST });
      s.addText(e[2], { x: x + 0.2, y: 3.45, w: cw - 0.4, h: 0.95, fontFace: "Cambria", fontSize: 17, italic: true, bold: true, color: NAVY, margin: 0, isTextBox: true, valign: "top", objectName: "Cita " + e[1] });
      txt(s, e[3], { x: x + 0.2, y: 4.45, w: cw - 0.4, h: 0.45, fontSize: 11, color: G4, valign: "top" });
    } else {
      const ps = [["fortuno_bw.jpg", "Fortuño"], ["pierluisi_bw.jpg", "Pierluisi"], ["gonzalez_bw.jpg", "González"]];
      ps.forEach((p, j) => {
        const px = x + j * 0.97;
        s.addImage({ path: A(p[0]), x: px, y: 2.85, w: 0.88, h: 1.1, altText: "Retrato oficial de " + p[1], objectName: "Retrato " + p[1] });
        txt(s, p[1], { x: px - 0.05, y: 4.0, w: 0.98, h: 0.25, fontSize: 10, color: G4, align: "center" });
      });
      rect(s, { x, y: 4.35, w: cw, h: 0.65, fill: { color: PAPER } }, "Documento Ley 7");
      txt(s, "Ley 7-2017: «para la Descolonización Inmediata»", { x: x + 0.12, y: 4.37, w: cw - 0.24, h: 0.6, fontSize: 11, italic: true, color: NAVY, valign: "middle" });
    }
    txt(s, e[4], { x, y: 5.15, w: cw, h: 0.75, fontSize: 14, color: NAVY, valign: "top" });
  });
  rect(s, { x: 0.6, y: 6.05, w: 12.15, h: 0.62, fill: { color: "EAF0F8" } }, "Advertencia");
  txt(s, "Advertencia: ninguna fuente consultada atribuye de forma concluyente un aumento de votos a una campaña específica.", { x: 0.8, y: 6.05, w: 11.8, h: 0.62, fontSize: 14, italic: true, color: NAVY, valign: "middle" });
  source(s, "Fuentes: Romero Barceló, La estadidad es para los pobres (1973); Ley Núm. 1 de 1993; Ley 7-2017. Retratos: U.S. House / GPO, dominio público.");
  s.addNotes(
`[13:45–15:15] Pasemos al PNP como protagonista. Más allá de un lema constante, el partido ha cambiado la forma de explicar la estadidad, y podemos distinguir cuatro etapas.

Primera, con Luis A. Ferré: la «estadidad jíbara», la idea de que la integración no exigía renunciar al idioma español ni a la identidad puertorriqueña. Respondía al temor cultural que el PPD subrayaba.

Segunda, con Carlos Romero Barceló: el argumento económico y de clase, resumido en su libro de 1973 «La estadidad es para los pobres»: igualdad en fondos y programas federales.

Tercera, con Pedro Rosselló: la igualdad ciudadana. Derechos plenos, voto presidencial y representación con voto. Su primera ley, la Ley 1 de 1993, restituyó el inglés como idioma oficial junto al español.

Cuarta, desde Fortuño hasta Pierluisi y Jenniffer González: el lenguaje de la descolonización y del mandato democrático. La ley de 2017 se tituló «para la Descolonización Inmediata».

Una advertencia de rigor: no hemos encontrado evidencia que atribuya un aumento de votos a una campaña concreta.`);
}

// =====================================================================
// 13. PNP — acciones documentadas (carriles)
// =====================================================================
{
  const s = newSlide("OSCURO", "El PNP");
  kicker(s, "EL PNP  ·  ACCIONES DOCUMENTADAS, 1967–2024", true);
  title(s, "Tres frentes: partido, gobierno y Washington");
  const lanes = [
    ["PARTIDO", "Actividad partidista", 1.82, 1.2],
    ["GOBIERNO DE PR", "Actos oficiales bajo administraciones del PNP", 3.12, 1.2],
    ["COMISIONADO RESIDENTE", "Gestiones del PNP en el Congreso", 4.42, 2.35],
  ];
  lanes.forEach((l, i) => {
    rect(s, { x: 0.5, y: l[2], w: 12.35, h: l[3] - 0.08, fill: { color: i % 2 ? LANE : INK } }, "Carril " + l[0]);
    txt(s, l[0], { x: 0.65, y: l[2] + 0.15, w: 1.95, h: 0.45, fontSize: 11, bold: true, charSpacing: 1, color: BRASS, valign: "top" });
    txt(s, l[1], { x: 0.65, y: l[2] + 0.6, w: 1.85, h: 0.5, fontSize: 10, color: SKY, valign: "top" });
  });
  const card = (x, y, w, h, yr, t) => {
    rect(s, { x, y, w, h, fill: { color: WHITE } }, "Acción " + yr);
    txt(s, yr, { x: x + 0.1, y: y + 0.06, w: w - 0.2, h: 0.27, fontFace: "Cambria", fontSize: 13, bold: true, color: EST });
    txt(s, t, { x: x + 0.1, y: y + 0.33, w: w - 0.2, h: h - 0.38, fontSize: 11, color: NAVY, valign: "top" });
  };
  // Partido
  const P = [["1967–68", "Fundación (20-ago-1967) y victoria de Ferré en 1968"], ["1991", "Campaña por el «No» en el referéndum de derechos democráticos"], ["2012", "Campaña: «No» al territorio y estadidad en la 2.ª pregunta"], ["2020", "Campaña por el «Sí» en la primera consulta binaria"]];
  P.forEach((p, i) => card(2.7 + i * 2.53, 1.9, 2.4, 1.0, p[0], p[1]));
  // Gobierno
  const Gv = [["1993", "Ley 22: plebiscito"], ["1998", "Ley 249: plebiscito"], ["2011", "Ley 283: consulta de 2012"], ["2017", "Leyes 7 y 30: consulta y Comisión de Igualdad"], ["2020", "Leyes 51, 165 y 167"], ["2024", "Orden Ejecutiva OE-2024-016"]];
  Gv.forEach((g, i) => card(2.7 + i * 1.69, 3.2, 1.59, 1.0, g[0], g[1]));
  // Comisionado
  const R = [
    [null, "1993–2001", "Carlos Romero Barceló: impulsó H.R. 856 (Young), aprobado 209–208 en 1998"],
    ["fortuno_bw.jpg", "2005–2009", "Luis Fortuño: impulsó con José Serrano H.R. 900 (2007), aprobado en comité"],
    ["pierluisi_bw.jpg", "2009–2017", "Pedro Pierluisi: autor de H.R. 2499, aprobado 223–169 (2010)"],
    ["gonzalez_bw.jpg", "2017–2025", "Jenniffer González: H.R. 6246 (2018), H.R. 1522 (2021) y H.R. 8393 (2022)"],
  ];
  R.forEach((r, i) => {
    const x = 2.7 + i * 2.53, y = 4.52, w = 2.4, h = 2.08;
    rect(s, { x, y, w, h, fill: { color: WHITE } }, "Comisionado " + r[1]);
    let tx = x + 0.1, tw = w - 0.2;
    if (r[0]) { s.addImage({ path: A(r[0]), x: x + 0.1, y: y + 0.1, w: 0.72, h: 0.9, altText: "Retrato oficial", objectName: "Retrato " + r[1] }); }
    txt(s, r[1], { x: r[0] ? x + 0.92 : tx, y: y + 0.1, w: r[0] ? 1.4 : tw, h: 0.3, fontFace: "Cambria", fontSize: 13, bold: true, color: EST });
    txt(s, r[2], { x: tx, y: y + 1.05, w: tw, h: 0.98, fontSize: 11, color: NAVY, valign: "top" });
  });
  source(s, "Fuentes: leyes de PR citadas; Congress.gov (H.R. 856, 900, 2499, 6246, 1522, 8393); CEE. Retratos: U.S. House / GPO Pictorial Directory, dominio público.", true);
  s.addNotes(
`[15:15–16:45] Esta infografía responde a una petición clave: distinguir lo que hizo el PNP como partido de lo que hicieron las instituciones de gobierno.

Primer carril, el partido: su fundación en 1967 y la victoria de Ferré en 1968; la campaña por el «No» en el referéndum de derechos democráticos de 1991, que el PNP ganó; y las campañas de 2012 y 2020 a favor de la estadidad y del Sí.

Segundo carril, el gobierno de Puerto Rico bajo administraciones del PNP: son actos oficiales, financiados con fondos públicos. Las leyes 22 de 1993, 249 de 1998 y 283 de 2011; las leyes 7 y 30 de 2017; las leyes 51, 165 y 167 de 2020; y la orden ejecutiva de 2024.

Tercer carril, Washington: los comisionados residentes del PNP. Romero Barceló impulsó el proyecto Young; Fortuño impulsó junto a José Serrano la Puerto Rico Democracy Act de 2007, aprobada en comité; Pierluisi fue autor de H.R. 2499, aprobada por la Cámara en 2010; y Jenniffer González presentó proyectos de admisión en 2018 y 2021 y fue coautora de la Puerto Rico Status Act, aprobada por la Cámara en 2022.`);
}

// =====================================================================
// 14. CONGRESO
// =====================================================================
{
  const s = newSlide("CLARO", "El Congreso");
  kicker(s, "EL CONGRESO DE ESTADOS UNIDOS  ·  LA DECISIÓN FINAL");
  title(s, "La Cámara aprobó tres proyectos; el Senado, ninguno");
  rect(s, { x: 0.6, y: 1.85, w: 3.6, h: 4.0, fill: { color: NAVY } }, "Cita constitucional");
  txt(s, "CONSTITUCIÓN DE EE. UU.\nART. IV, SECCIÓN 3", { x: 0.85, y: 2.05, w: 3.1, h: 0.55, fontSize: 11, bold: true, charSpacing: 2, color: BRASS });
  s.addText("«El Congreso podrá admitir nuevos Estados en esta Unión…»", { x: 0.85, y: 2.75, w: 3.1, h: 1.6, fontFace: "Cambria", fontSize: 22, italic: true, color: WHITE, margin: 0, isTextBox: true, valign: "top", objectName: "Cita Art. IV" });
  txt(s, "Ningún plebiscito local obliga al Congreso.", { x: 0.85, y: 4.75, w: 3.1, h: 0.8, fontSize: 15, bold: true, color: SKY, valign: "top" });
  const votes = [
    ["1998", "H.R. 856 · Proyecto Young", "Proceso hacia la autodeterminación", 209, 208],
    ["2010", "H.R. 2499 · Pierluisi", "Puerto Rico Democracy Act", 223, 169],
    ["2022", "H.R. 8393", "Puerto Rico Status Act", 233, 191],
  ];
  votes.forEach((v, i) => {
    const y = 1.85 + i * 1.35;
    txt(s, v[0], { x: 4.6, y, w: 1.2, h: 0.55, fontFace: "Cambria", fontSize: 28, bold: true, color: NAVY });
    txt(s, v[1], { x: 5.9, y: y + 0.02, w: 4.2, h: 0.3, fontSize: 15, bold: true, color: NAVY });
    txt(s, v[2], { x: 5.9, y: y + 0.32, w: 4.2, h: 0.28, fontSize: 12, color: G4 });
    const tot = v[3] + v[4], BW = 6.85, yw = BW * v[3] / tot;
    rect(s, { x: 5.9, y: y + 0.7, w: yw, h: 0.36, fill: { color: EST } }, "A favor " + v[0]);
    rect(s, { x: 5.9 + yw, y: y + 0.7, w: BW - yw, h: 0.36, fill: { color: G2 } }, "En contra " + v[0]);
    txt(s, v[3] + " a favor", { x: 6.0, y: y + 0.7, w: 2, h: 0.36, fontSize: 12, bold: true, color: WHITE, valign: "middle" });
    txt(s, v[4] + " en contra", { x: 5.9 + BW - 2.1, y: y + 0.7, w: 2.0, h: 0.36, fontSize: 12, bold: true, color: NAVY, valign: "middle", align: "right" });
    txt(s, "Senado: no lo votó", { x: 10.3, y: y + 0.05, w: 2.45, h: 0.3, fontSize: 12, italic: true, color: BRASS, align: "right" });
  });
  const ms = [["1989–91", "Proyectos Johnston: no llegan al pleno del Senado"], ["2014", "P.L. 113-76: $2.5 millones para una consulta avalada por el DOJ"], ["2017 y 2020", "El DOJ no aprueba las papeletas de PR"], ["2023", "Status Act se presenta de nuevo (H.R. 2757)"]];
  ms.forEach((m, i) => {
    const x = 0.6 + i * 3.08;
    rect(s, { x, y: 6.0, w: 2.93, h: 0.88, fill: { color: PAPER } }, "Hito " + m[0]);
    txt(s, m[0], { x: x + 0.12, y: 6.05, w: 2.7, h: 0.27, fontFace: "Cambria", fontSize: 13, bold: true, color: EST });
    txt(s, m[1], { x: x + 0.12, y: 6.32, w: 2.7, h: 0.52, fontSize: 11, color: NAVY, valign: "top" });
  });
  source(s, "Fuentes: Constitución de EE. UU., Art. IV, Sec. 3; Clerk of the House (votaciones nominales); Congress.gov; cartas del DOJ (2017, 2020).");
  s.addNotes(
`[16:45–18:00] Todo este esfuerzo termina en Washington. El artículo IV, sección 3 de la Constitución federal establece que el Congreso podrá admitir nuevos estados. Por eso ningún plebiscito local, gane quien gane, obliga al Congreso.

La Cámara de Representantes ha aprobado tres proyectos relacionados con el estatus: el proyecto Young en 1998, por un voto, 209 a 208; la Puerto Rico Democracy Act de Pierluisi en 2010, 223 a 169; y la Puerto Rico Status Act en diciembre de 2022, 233 a 191, que ofrecía estadidad, independencia o libre asociación. Ninguno fue votado por el pleno del Senado.

Otros hitos: los proyectos del senador Johnston entre 1989 y 1991 no avanzaron; en 2014 el Congreso asignó 2.5 millones para una consulta avalada por el Departamento de Justicia, que luego no aprobó las papeletas de 2017 ni de 2020; y en 2023 se presentó de nuevo la Status Act.

La lectura objetiva: el PNP ha logrado que la Cámara vote, pero no ha logrado superar el Senado.`);
}

// =====================================================================
// 15. CONCLUSIONES Y REFERENCIAS
// =====================================================================
{
  const s = newSlide("OSCURO", "Cierre");
  kicker(s, "CONCLUSIONES Y REFERENCIAS ESENCIALES", true);
  title(s, "Lo que muestran siete consultas");
  const cc = [
    ["834,191", "Máximo de votos estadistas (2012); el mínimo moderno fue 2017."],
    ["23–35%", "Banda aproximada del voto estadista sobre electores inscritos."],
    ["7 papeletas", "Opciones, boicots y blancos cambian los porcentajes."],
    ["0 votaciones", "en el pleno del Senado; la admisión sigue pendiente."],
  ];
  cc.forEach((c, i) => {
    const x = 0.6 + i * 3.08;
    rect(s, { x, y: 1.8, w: 2.93, h: 1.75, fill: { color: INK } }, "Conclusión " + (i + 1));
    txt(s, c[0], { x: x + 0.18, y: 1.9, w: 2.6, h: 0.65, fontFace: "Cambria", fontSize: 28, bold: true, color: i === 0 ? SKY : BRASS });
    txt(s, c[1], { x: x + 0.18, y: 2.6, w: 2.6, h: 0.85, fontSize: 14, color: WHITE, valign: "top" });
  });
  txt(s, "REFERENCIAS ESENCIALES", { x: 0.6, y: 3.75, w: 6, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: BRASS });
  const refs1 = [
    "Comisión Estatal de Elecciones (CEE). Resultados y certificaciones de los plebiscitos de 1967, 1993, 1998, 2012, 2017, 2020 y 2024 (certificación final 2024: 17-ene-2025).",
    "Leyes de PR: Núm. 1 de 1966; 22-1993; 249-1998; 283-2011; 7-2017; 30-2017; 51-2020; 165-2020; 167-2020. Orden Ejecutiva OE-2024-016.",
    "Tribunal Supremo de PR: Báez Galib v. Rosselló, 99 TSPR 3 (1999); 2024 TSPR 95.",
    "Congreso de EE. UU.: H.R. 856 (1998); H.R. 2499 (2010); H.R. 8393 (2022); P.L. 113-76 (2014). Clerk of the House, votaciones nominales.",
  ];
  const refs2 = [
    "Departamento de Justicia: carta de Dana Boente (13-abr-2017); carta de Jeffrey Rosen (jul-2020).",
    "President's Task Force on Puerto Rico's Status, informes de 2005, 2007 y 2011.",
    "Romero Barceló, C. La estadidad es para los pobres (1973).",
    "Prensa: Primera Hora; El Nuevo Día; Puerto Rico Report (resultados certificados 2024).",
    "Imágenes: retratos oficiales de L. Fortuño, P. Pierluisi y J. González-Colón (U.S. House / GPO, dominio público, vía unitedstates/images). Mapa: límites municipales, U.S. Census Bureau. Papeletas: recreaciones tipográficas.",
  ];
  const bl = (arr) => arr.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < arr.length - 1, paraSpaceAfter: 6 } }));
  s.addText(bl(refs1), { x: 0.6, y: 4.05, w: 5.95, h: 2.85, fontFace: "Calibri", fontSize: 11.5, color: WHITE, margin: 0, valign: "top", isTextBox: true, objectName: "Referencias 1" });
  s.addText(bl(refs2), { x: 6.8, y: 4.05, w: 5.95, h: 2.85, fontFace: "Calibri", fontSize: 11.5, color: WHITE, margin: 0, valign: "top", isTextBox: true, objectName: "Referencias 2" });
  s.addNotes(
`[18:00–19:30] Cierro con cuatro conclusiones.

Primera: el voto estadista absoluto alcanzó su máximo en 2012, con 834,191 votos, y su punto más bajo desde 1967 en 2017, el año del 97 %.

Segunda: medido sobre todo el electorado inscrito, el apoyo explícito a la estadidad se ha mantenido en una banda relativamente estable, entre 23 % y 35 %. El salto de 39 % en 1967 a mayorías recientes refleja tanto un crecimiento real desde 1967 como cambios en el diseño de las papeletas y en la participación de la oposición.

Tercera: no existen dos consultas idénticas. Opciones incluidas, boicots y votos en blanco cambian los porcentajes tanto como las preferencias.

Cuarta: el PNP ha sido el motor institucional de las consultas y de la gestión en Washington; consiguió tres votaciones favorables en la Cámara, pero ninguna en el Senado. La admisión sigue siendo una decisión del Congreso.

Las referencias completas aparecen en pantalla. Muchas gracias.`);
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("OK", OUT);
})();
