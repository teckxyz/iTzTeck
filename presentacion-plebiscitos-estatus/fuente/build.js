// “Los plebiscitos de estatus político de Puerto Rico” — generador (pptxgenjs)
// Letra mínima 14 pt, una sola tipografía (Calibri), 16:9, notas con tiempos, APA 7.
const pptxgen = require("pptxgenjs");
const path = require("path");
const fs = require("fs");
const { REFS, BY, apa, full } = require("./refs.js");
const { applyTheme } = require("/root/.claude/skills/synced/82d31fab-af32-464f-95b5-62251846aad6_ca7031fa-2567-4c63-ae5c-6fe906ef7121/pptx/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck.pptx";
const A = (f) => path.join(__dirname, "assets", f);
const FONT = "Calibri", MIN = 14;

// Paleta inspirada en la bandera (azul, rojo, blanco) + colores neutros por opción de estatus
const NAVY = "0A2A5E", BLUE = "1F5FAD", RED = "C8102E", WHITE = "FFFFFF", PAPER = "F3F5F8", LINE = "DCE1E8";
const G3 = "5F6B7A", G4 = "3E4856", SKY = "A9C4E8";
const OPT = { EST: "2F6DB5", ELA: "B5473F", IND: "3E7D5A", LA: "C9A227", NIN: "8C96A3" };

const THEME = { name: "Estatus PR", headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1: NAVY, lt1: WHITE, dk2: "13294B", lt2: PAPER, accent1: OPT.EST, accent2: OPT.ELA, accent3: OPT.IND, accent4: OPT.LA, accent5: OPT.NIN, accent6: RED, hlink: BLUE, folHlink: G4 } };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Los plebiscitos de estatus político de Puerto Rico";
pres.subject = "Evolución histórica desde la fundación del ELA hasta la actualidad";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
const CF = "+mn-lt";

const titlePH = (color) => ({ placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.6, w: 12.1, h: 0.8, fontFace: FONT, fontSize: 32, bold: true, color, valign: "top", align: "left", margin: 0 }, text: "" } });
const SN = (c) => ({ x: 12.2, y: 6.98, w: 0.55, h: 0.35, fontFace: FONT, fontSize: 14, color: c, align: "right" });
pres.defineSlideMaster({ title: "CLARO", background: { color: WHITE }, objects: [titlePH(NAVY)], slideNumber: SN(G3) });
pres.defineSlideMaster({ title: "OSCURO", background: { color: NAVY }, objects: [titlePH(WHITE)], slideNumber: SN(SKY) });
pres.defineSlideMaster({ title: "PORTADA", background: { color: NAVY }, objects: [] });

// ---------- utilidades ----------
const DOC = []; // datos para el documento de entrega
const CITED = new Set();
let section = "";
function slide(master, sec) { if (sec !== section) { pres.addSection({ title: sec }); section = sec; } return pres.addSlide({ masterName: master, sectionTitle: sec }); }
function chk(o, w) { const f = o.fontSize == null ? MIN : o.fontSize; if (f < MIN) throw new Error(`Letra ${f} pt en “${w}”`); }
function T(s, text, o) {
  const opts = Object.assign({ fontFace: FONT, fontSize: MIN, margin: 0, isTextBox: true }, o);
  chk(opts, typeof text === "string" ? text.slice(0, 40) : "runs");
  if (Array.isArray(text)) text.forEach((r) => r.options && chk(r.options, r.text));
  s.addText(text, opts);
}
function star(s, x, y, size, color) { s.addShape(pres.shapes.STAR_5_POINT, { x, y, w: size, h: size, fill: { color }, line: { color, width: 0 }, objectName: "Estrella" }); }
function kicker(s, text, dark) { T(s, text, { x: 0.6, y: 0.22, w: 11, h: 0.3, bold: true, charSpacing: 2, color: dark ? SKY : BLUE }); }
function title(s, t) { s.addText(t, { placeholder: "title" }); }
function box(s, o, name) { s.addShape(pres.shapes.RECTANGLE, Object.assign({ line: { color: o.fill ? o.fill.color : WHITE, width: 0 } }, o, { objectName: name || "Forma" })); }
function fmt(n) { return n.toLocaleString("en-US"); }
function sources(s, keys, dark, extra) {
  keys.forEach((k) => CITED.add(k));
  const c = apa(keys);
  const line = "Fuentes: " + c + (extra ? ". " + extra : "");
  const two = line.length > 150;
  T(s, line, { x: 0.6, y: two ? 6.72 : 6.9, w: 11.5, h: two ? 0.62 : 0.45, color: dark ? SKY : G3, valign: "middle", objectName: "Fuentes" });
  return c;
}
function finish(s, d) {
  const c = sources(s, d.src, d.dark, d.extra);
  s.addNotes(d.notes + "\n\nCitas de esta diapositiva (APA 7): " + c);
  DOC.push({ n: DOC.length + 1, title: d.title, screen: d.screen, visual: d.visual, notes: d.notes, time: d.time, cites: c });
}
function photo(s, file, x, y, w, name) { s.addImage({ path: A(file), x, y, w, h: w * 1.25, altText: name, objectName: "Retrato " + name }); }
function initials(s, txt, x, y, w) { box(s, { x, y, w, h: w * 1.25, fill: { color: PAPER } }, "Sin foto"); T(s, txt, { x, y, w, h: w * 1.25, fontSize: 20, bold: true, color: G3, align: "center", valign: "middle" }); }
function chartBase() { return { catAxisLabelFontFace: CF, valAxisLabelFontFace: CF, dataLabelFontFace: CF, legendFontFace: CF, titleFontFace: CF, catAxisLabelFontSize: 14, valAxisLabelFontSize: 14, dataLabelFontSize: 14, legendFontSize: 14, titleFontSize: 16 }; }
// ficha de etiqueta/valor
function ficha(s, rows, x, y, w, rowH, opts = {}) {
  const tbl = rows.map((r) => [
    { text: r[0], options: { bold: true, color: opts.dark ? SKY : BLUE, fontSize: 14 } },
    { text: r[1], options: { color: opts.dark ? WHITE : NAVY, fontSize: 14 } },
  ]);
  s.addTable(tbl, { x, y, w, colW: [opts.labelW || 1.9, w - (opts.labelW || 1.9)], rowH, fontFace: FONT, valign: "middle", margin: [2, 5, 2, 5], border: { type: "solid", pt: 0.75, color: opts.dark ? "2A4A7A" : LINE }, fill: { color: opts.dark ? "102F66" : WHITE }, objectName: "Ficha" });
}
function barChart(s, labels, values, colors, o) {
  s.addChart(pres.charts.BAR, [{ name: o.name || "Votos", labels, values }], Object.assign(chartBase(), {
    x: o.x, y: o.y, w: o.w, h: o.h, barDir: "bar", barGapWidthPct: 40, chartColors: colors,
    catAxisOrientation: "maxMin", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, valAxisMaxVal: o.max,
    catAxisLabelColor: o.dark ? WHITE : NAVY, catAxisLineShow: false,
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: o.fmt || "#,##0", dataLabelColor: o.dark ? WHITE : NAVY,
    showLegend: false, showTitle: !!o.title, title: o.title, titleColor: o.dark ? WHITE : NAVY, objectName: "Gráfica " + (o.name || ""),
  }));
}

// =====================================================================
// 1. PORTADA
// =====================================================================
{
  const s = slide("PORTADA", "Introducción");
  s.addImage({ path: A("capitolio.jpg"), x: 6.6, y: 0, w: 6.733, h: 7.5, sizing: { type: "cover", w: 6.733, h: 7.5 }, altText: "Capitolio de Puerto Rico", objectName: "Foto Capitolio" });
  box(s, { x: 6.6, y: 6.7, w: 6.733, h: 0.8, fill: { color: NAVY, transparency: 25 } }, "Banda crédito");
  T(s, "Capitolio de Puerto Rico. Foto: Brad Clinesmith (2016), CC BY-SA 2.0, Wikimedia Commons.", { x: 6.8, y: 6.75, w: 6.4, h: 0.7, color: WHITE, valign: "middle" });
  T(s, "PRESENTACIÓN ACADÉMICA", { x: 0.7, y: 0.75, w: 5, h: 0.34, bold: true, charSpacing: 3, color: SKY });
  T(s, "Los plebiscitos de estatus político de Puerto Rico", { x: 0.7, y: 1.3, w: 5.7, h: 2.0, fontSize: 38, bold: true, color: WHITE, valign: "top" });
  T(s, "Evolución histórica desde la fundación del Estado Libre Asociado hasta la actualidad", { x: 0.7, y: 3.35, w: 5.6, h: 1.0, fontSize: 19, italic: true, color: SKY, valign: "top" });
  [["Estudiante", "Miguel A. Caraballo Rodríguez"], ["Curso", "POSC 355"], ["Profesor", "Jaime Darío Vélez Ramos"], ["Fecha", "2 de diciembre de 2026"]].forEach((r, i) => {
    const y = 4.75 + i * 0.48;
    T(s, r[0].toUpperCase(), { x: 0.7, y, w: 1.6, h: 0.4, bold: true, charSpacing: 2, color: RED === "" ? SKY : "F2A7B1", valign: "middle" });
    T(s, r[1], { x: 2.3, y, w: 4.1, h: 0.4, fontSize: 17, color: WHITE, valign: "middle", objectName: "Portada " + r[0] });
  });
  const notes = `[0:00–0:20 · 20 s] Buenos días. Mi nombre es Miguel A. Caraballo Rodríguez. Presento “Los plebiscitos de estatus político de Puerto Rico”, un recorrido desde la fundación del Estado Libre Asociado, en 1952, hasta hoy, para entender por qué la pregunta del estatus sigue abierta.`;
  s.addNotes(notes + "");
  DOC.push({ n: 1, title: "Portada", screen: ["Título y subtítulo", "Estudiante (Miguel A. Caraballo Rodríguez), curso (POSC 355) profesor (Jaime Darío Vélez Ramos) y fecha (2 de diciembre de 2026)"], visual: "Fotografía del Capitolio de Puerto Rico (Brad Clinesmith, 2016, CC BY-SA 2.0).", notes, time: "0:20", cites: "Crédito de la imagen en pantalla." });
}

// =====================================================================
// 2. INTRODUCCIÓN + LÍNEA DE TIEMPO
// =====================================================================
{
  const s = slide("CLARO", "Introducción");
  kicker(s, "INTRODUCCIÓN");
  title(s, "Siete consultas, ninguna decisión del Congreso");
  const stats = [["1898", "Puerto Rico pasa a la soberanía de EE. UU."], ["7", "consultas de estatus entre 1967 y 2024"], ["0", "consultas vinculantes para el Congreso"]];
  stats.forEach((st, i) => {
    const x = 0.6 + i * 2.45;
    box(s, { x, y: 1.55, w: 2.3, h: 2.05, fill: { color: PAPER } }, "Dato " + st[0]);
    T(s, st[0], { x: x + 0.15, y: 1.62, w: 2.0, h: 0.75, fontSize: 40, bold: true, color: i === 2 ? RED : NAVY });
    T(s, st[1], { x: x + 0.15, y: 2.42, w: 2.05, h: 1.1, color: G4, valign: "top" });
  });
  box(s, { x: 8.1, y: 1.55, w: 4.65, h: 2.05, fill: { color: NAVY } }, "Ruta");
  T(s, "OBJETIVO Y RUTA", { x: 8.3, y: 1.62, w: 4.3, h: 0.3, bold: true, charSpacing: 2, color: SKY });
  T(s, [
    { text: "1. Antecedentes y fundación del ELA", options: { breakLine: true } },
    { text: "2. Los siete plebiscitos", options: { breakLine: true } },
    { text: "3. Líderes de cada movimiento", options: { breakLine: true } },
    { text: "4. Comparación y papel del Congreso", options: { breakLine: true } },
    { text: "5. Conclusión" },
  ], { x: 8.3, y: 1.97, w: 4.35, h: 1.6, color: WHITE, valign: "top", paraSpaceAfter: 2 });
  // línea de tiempo (marcadores equidistantes, no a escala)
  const ev = [["1898", "Tratado de París"], ["1900", "Ley Foraker"], ["1917", "Ley Jones"], ["1950", "Ley 600"], ["1952", "ELA"], ["1967", "Plebiscito"], ["1993", "Plebiscito"], ["1998", "Plebiscito"], ["2012", "Plebiscito"], ["2017", "Plebiscito"], ["2020", "Plebiscito"], ["2024", "Plebiscito"], ["2026", "Petición de admisión"]];
  const x0 = 1.0, x1 = 12.15, ay = 5.05;
  s.addShape(pres.shapes.LINE, { x: x0 - 0.2, y: ay, w: x1 - x0 + 0.4, h: 0, line: { color: NAVY, width: 2 }, objectName: "Eje" });
  ev.forEach((e, i) => {
    const cx = x0 + i * (x1 - x0) / (ev.length - 1);
    const pleb = e[1] === "Plebiscito";
    s.addShape(pres.shapes.OVAL, { x: cx - 0.11, y: ay - 0.11, w: 0.22, h: 0.22, fill: { color: pleb ? RED : NAVY }, line: { color: WHITE, width: 1.5 }, objectName: "Hito " + e[0] });
    const up = i % 2 === 0;
    T(s, e[0], { x: cx - 0.6, y: up ? ay - 0.78 : ay + 0.2, w: 1.2, h: 0.32, bold: true, fontSize: 16, color: pleb ? RED : NAVY, align: "center" });
    T(s, e[1], { x: cx - 0.85, y: up ? ay - 0.48 : ay + 0.5, w: 1.7, h: 0.32, color: G4, align: "center" });
  });
  T(s, "Línea de tiempo 1898–2026 (marcas equidistantes; no a escala). Rojo: plebiscitos de estatus.", { x: 0.6, y: 6.15, w: 12, h: 0.34, italic: true, color: G3 });
  finish(s, {
    title: "Introducción: importancia del debate", time: "1:40", src: ["garrett24", "ep_paris", "metro26"],
    screen: ["Tres datos: 1898 (cambio de soberanía), 7 consultas, 0 vinculantes", "Objetivo y ruta de la exposición en cinco partes", "Línea de tiempo 1898–2026"],
    visual: "Línea de tiempo histórica desde 1898 hasta 2026 (requerida) y tarjetas de datos.",
    notes: `[0:20–2:00 · 1 min 40 s] Comienzo con un dato que resume el problema: desde 1967, Puerto Rico ha celebrado siete consultas sobre su estatus y ninguna ha cambiado su relación con Estados Unidos. La razón es jurídica: el Congreso conserva la autoridad sobre los territorios; por eso, los plebiscitos locales expresan preferencias, pero no obligan a Washington.

El tema importa porque atraviesa casi toda la vida pública. Define a los principales partidos, condiciona la economía y determina derechos políticos: los puertorriqueños son ciudadanos estadounidenses desde 1917, pero quienes viven en la isla no votan por el presidente y su comisionado residente no vota en el pleno de la Cámara federal.

La línea de tiempo resume el recorrido: el cambio de soberanía en 1898, las leyes orgánicas, el Estado Libre Asociado en 1952, las siete consultas y la petición formal de admisión que firmó la gobernadora en octubre de 2026.

Mi objetivo es explicar el origen del debate, analizar cada plebiscito con cifras certificadas y examinar por qué el asunto sigue sin resolverse. Seguiré cinco pasos: antecedentes, plebiscitos, líderes, comparación y papel del Congreso, y conclusión. Empecemos por los antecedentes.`,
  });
}

// =====================================================================
// 3. ANTECEDENTES
// =====================================================================
{
  const s = slide("CLARO", "Antecedentes");
  kicker(s, "ANTECEDENTES HISTÓRICOS · 1898–1950");
  title(s, "De la cesión de 1898 a la autorización constitucional de 1950");
  s.addImage({ path: A("tratadoparis.jpg"), x: 0.6, y: 1.5, w: 4.6, h: 4.6 * 713 / 960, altText: "Litografía de la firma del Tratado de París", objectName: "Tratado de París" });
  T(s, "Firma del Tratado de París (1898). Litografía de Kurz & Allison; Biblioteca del Congreso; dominio público.", { x: 0.6, y: 4.98, w: 4.6, h: 0.75, color: G3, valign: "top" });
  const cards = [
    ["1898", "Tratado de París", "España cede Puerto Rico a EE. UU. (10 de diciembre)."],
    ["1900", "Ley Foraker", "Gobierno civil; el gobernador lo nombra el presidente de EE. UU."],
    ["1917", "Ley Jones", "Ciudadanía estadounidense, tres poderes y carta de derechos."],
    ["1950", "Ley Pública 600", "Autoriza a Puerto Rico a redactar su propia constitución."],
  ];
  cards.forEach((c, i) => {
    const x = 5.55 + (i % 2) * 3.65, y = 1.5 + Math.floor(i / 2) * 2.3;
    box(s, { x, y, w: 3.5, h: 2.1, fill: { color: PAPER } }, "Hito " + c[0]);
    T(s, c[0], { x: x + 0.2, y: y + 0.12, w: 1.4, h: 0.55, fontSize: 28, bold: true, color: RED });
    T(s, c[1], { x: x + 0.2, y: y + 0.68, w: 3.1, h: 0.36, fontSize: 18, bold: true, color: NAVY });
    T(s, c[2], { x: x + 0.2, y: y + 1.07, w: 3.1, h: 0.95, color: G4, valign: "top" });
  });
  T(s, "Constante del período: el Congreso define el gobierno de la isla.", { x: 5.55, y: 6.2, w: 7.2, h: 0.4, bold: true, color: NAVY });
  finish(s, {
    title: "Antecedentes históricos: 1898, 1900, 1917 y 1950", time: "0:40", src: ["ep_paris", "garrett24"],
    screen: ["Tratado de París (1898)", "Ley Foraker (1900)", "Ley Jones (1917)", "Ley Pública 600 (1950)"],
    visual: "Litografía de la firma del Tratado de París (Kurz & Allison, Biblioteca del Congreso) y cuatro tarjetas cronológicas.",
    notes: `[2:00–2:40 · 40 s] Con el Tratado de París, firmado el 10 de diciembre de 1898, España cedió Puerto Rico a Estados Unidos. En 1900, la Ley Foraker sustituyó el gobierno militar por uno civil, aunque el gobernador seguía siendo nombrado por el presidente. En 1917, la Ley Jones creó tres ramas de gobierno, una carta de derechos y extendió la ciudadanía estadounidense. Finalmente, la Ley Pública 600 de 1950 autorizó a Puerto Rico a redactar su propia constitución. Fíjense en la constante: cada paso lo decidió el Congreso. Eso nos lleva a 1952.`,
  });
}

// =====================================================================
// 4. FUNDACIÓN DEL ELA (1952)
// =====================================================================
{
  const s = slide("OSCURO", "Antecedentes");
  kicker(s, "FUNDACIÓN DEL ESTADO LIBRE ASOCIADO · 1952", true);
  title(s, "1952: una constitución propia dentro del marco federal");
  s.addImage({ path: A("eisenhower_munoz_loc.jpg"), x: 0.6, y: 1.5, w: 5.4, h: 5.4 * 696 / 1024, altText: "Luis Muñoz Marín y Dwight D. Eisenhower en San Juan, 1960", objectName: "Muñoz Marín y Eisenhower" });
  T(s, "Luis Muñoz Marín (der.) recibe al presidente Eisenhower en San Juan, 1960. Foto: M. S. Trikosko, Biblioteca del Congreso.", { x: 0.6, y: 5.25, w: 5.4, h: 0.75, color: SKY, valign: "top" });
  const steps = [["1950", "Ley Pública 600: autoriza la constitución"], ["4 jun. 1951", "Referéndum acepta la Ley 600"], ["1951–1952", "Convención Constituyente"], ["3 mar. 1952", "Electores aprueban la Constitución"], ["3 jul. 1952", "Congreso la aprueba con enmiendas"], ["25 jul. 1952", "Muñoz Marín proclama el ELA"]];
  steps.forEach((st, i) => {
    const y = 1.5 + i * 0.72;
    s.addShape(pres.shapes.OVAL, { x: 6.45, y: y + 0.1, w: 0.36, h: 0.36, fill: { color: i === 5 ? RED : BLUE }, line: { color: WHITE, width: 1 }, objectName: "Paso " + (i + 1) });
    T(s, String(i + 1), { x: 6.45, y: y + 0.1, w: 0.36, h: 0.36, bold: true, color: WHITE, align: "center", valign: "middle" });
    T(s, st[0], { x: 7.0, y, w: 1.75, h: 0.56, bold: true, color: SKY, valign: "middle" });
    T(s, st[1], { x: 8.75, y, w: 4.0, h: 0.56, color: WHITE, valign: "middle" });
  });
  box(s, { x: 6.45, y: 5.9, w: 6.3, h: 0.85, fill: { color: "102F66" } }, "Cita Truman");
  T(s, "Truman: la Constitución fue adoptada “por una abrumadora mayoría” (1952).", { x: 6.65, y: 5.9, w: 6.0, h: 0.85, italic: true, color: WHITE, valign: "middle" });
  finish(s, {
    title: "Fundación del Estado Libre Asociado (1952)", time: "0:40", dark: true, src: ["truman", "ep_munoz", "garrett24"],
    screen: ["Proceso en seis pasos: Ley 600 → referéndum de 1951 → Convención → referéndum de 1952 → aprobación del Congreso → proclamación del 25 de julio", "Cita del mensaje de Truman"],
    visual: "Fotografía histórica de Muñoz Marín con Eisenhower (1960, Biblioteca del Congreso) y diagrama de proceso.",
    notes: `[2:40–3:20 · 40 s] El proceso culminó en 1952. El 4 de junio de 1951, el electorado aceptó la Ley 600; luego, una Convención Constituyente redactó la Constitución, aprobada en referéndum el 3 de marzo de 1952 por lo que el presidente Truman llamó “una abrumadora mayoría”. El Congreso la aprobó con enmiendas y Luis Muñoz Marín, primer gobernador electo, proclamó el Estado Libre Asociado el 25 de julio. Para sus defensores fue un pacto; para sus críticos, la isla siguió sujeta al Congreso. Ese desacuerdo explica los plebiscitos posteriores.`,
  });
}

// =====================================================================
// 5. ALTERNATIVAS DE ESTATUS (tabla)
// =====================================================================
{
  const s = slide("CLARO", "Antecedentes");
  kicker(s, "ALTERNATIVAS DE ESTATUS");
  title(s, "Cuatro alternativas, cuatro relaciones jurídicas distintas");
  const H = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontSize: 15 } });
  const name = (t, c) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: c }, fontSize: 15 } });
  const c = (t) => ({ text: t, options: { color: NAVY, fontSize: 14 } });
  const rows = [
    [H("Alternativa"), H("Soberanía"), H("Ciudadanía"), H("Representación y voto"), H("Base jurídica")],
    [name("ELA (actual)", OPT.ELA), c("Territorio bajo la autoridad del Congreso"), c("Estadounidense por ley (Ley Jones, 1917)"), c("Comisionado residente sin voto en el pleno; sin voto presidencial"), c("Cláusula territorial; Ley 600 y Constitución de 1952")],
    [name("Estadidad", OPT.EST), c("Estado de la Unión"), c("Estadounidense, garantizada por la Constitución"), c("Dos senadores, representantes con voto y voto presidencial"), c("Ley de admisión del Congreso (art. IV, § 3)")],
    [name("Independencia", OPT.IND), c("República soberana"), c("Propia; transición según ley o tratado"), c("Gobierno y relaciones exteriores propios"), c("Ley del Congreso y tratados")],
    [name("Libre asociación", OPT.LA), c("Nación soberana asociada"), c("Propia; vínculos según el pacto"), c("Pacto negociado y terminable (p. ej., Micronesia, Palau)"), c("Tratado o pacto de libre asociación")],
  ];
  s.addTable(rows, { x: 0.6, y: 1.5, w: 12.15, colW: [2.0, 2.35, 2.55, 2.85, 2.4], rowH: [0.45, 0.95, 0.95, 0.85, 0.95], fontFace: FONT, valign: "middle", margin: [3, 6, 3, 6], border: { type: "solid", pt: 0.75, color: LINE }, objectName: "Tabla de alternativas" });
  box(s, { x: 0.6, y: 6.05, w: 12.15, h: 0.7, fill: { color: PAPER } }, "Nota ELA mejorado");
  T(s, "Nota: el “ELA mejorado” o “culminado” fue considerado incompatible con la Constitución por senadores federales (2010) y por el Departamento de Justicia (2017).", { x: 0.8, y: 6.05, w: 11.8, h: 0.7, color: NAVY, valign: "middle" });
  finish(s, {
    title: "Alternativas de estatus político", time: "0:40", src: ["garrett24", "const"],
    screen: ["Tabla comparativa: ELA, estadidad, independencia y libre asociación", "Columnas: soberanía, ciudadanía, representación y base jurídica", "Nota sobre el “ELA mejorado”"],
    visual: "Tabla explicativa de diferencias políticas y jurídicas (requerida).",
    notes: `[3:20–4:00 · 40 s] Antes de las consultas conviene precisar las alternativas. El ELA actual mantiene a Puerto Rico como territorio bajo la autoridad del Congreso, con ciudadanía otorgada por ley. La estadidad lo convertiría en estado, con dos senadores, representantes con voto y voto presidencial. La independencia crearía una república soberana. La libre asociación también implica soberanía, pero con un pacto negociado con Estados Unidos, como los de Micronesia o Palau. Por último, el llamado “ELA mejorado” ha sido cuestionado por senadores federales y por el Departamento de Justicia.`,
  });
}

// =====================================================================
// 6. PLEBISCITO 1967
// =====================================================================
{
  const s = slide("CLARO", "Los plebiscitos");
  kicker(s, "PLEBISCITO 1 · 23 DE JULIO DE 1967");
  title(s, "1967: el ELA gana y la estadidad se reorganiza");
  ficha(s, [
    ["Gobernador", "Roberto Sánchez Vilella (PPD)"],
    ["Base legal", "Ley Núm. 1 de 23 de diciembre de 1966"],
    ["Opciones", "ELA · Estadidad · Independencia"],
    ["Líderes", "Muñoz Marín (ELA) · Luis A. Ferré (Estadistas Unidos)"],
    ["Controversia", "Abstención del PIP y del Partido Estadista Republicano"],
    ["Consecuencia", "Ferré funda el PNP y gana en 1968; el Congreso no actúa"],
  ], 0.6, 1.5, 6.6, 0.68, { labelW: 1.75 });
  barChart(s, ["ELA", "Estadidad", "Independencia"], [425132, 274312, 4248], [OPT.ELA, OPT.EST, OPT.IND], { x: 7.4, y: 1.45, w: 5.4, h: 3.2, max: 560000, name: "1967", title: "Votos certificados" });
  box(s, { x: 7.55, y: 4.85, w: 5.2, h: 1.85, fill: { color: PAPER } }, "Resumen 1967");
  T(s, [{ text: "ELA 60.4 % · Estadidad 39.0 % · Independencia 0.6 %", options: { bold: true, breakLine: true } }, { text: "Participación ≈ 66 % · Total: 707,293 papeletas", options: { breakLine: true } }, { text: "Símbolos: montaña (ELA), palma (estadidad), rueda de carreta (independencia)" }], { x: 7.75, y: 4.92, w: 4.9, h: 1.72, color: NAVY, valign: "top" });
  finish(s, {
    title: "Plebiscito de 1967", time: "0:40", src: ["alv67def", "alv67", "arana", "ep_rhc", "wk67"],
    screen: ["Ficha: gobernador, base legal, opciones, líderes, controversia y consecuencia", "Resultados y participación"],
    visual: "Gráfica de barras de votos certificados por opción; ficha técnica.",
    notes: `[4:00–4:40 · 40 s] El primer plebiscito se celebró el 23 de julio de 1967, bajo el gobernador Roberto Sánchez Vilella, conforme a la Ley Núm. 1 de 1966. Las opciones eran ELA, estadidad e independencia. El ELA, defendido por Muñoz Marín y el PPD, obtuvo 60.4 %. El PIP y el Partido Estadista Republicano llamaron a la abstención, pero Luis A. Ferré organizó Estadistas Unidos y la estadidad logró 39 %. La consecuencia fue política: Ferré fundó el PNP y ganó la gobernación en 1968. El Congreso no tomó acción.`,
  });
}

// =====================================================================
// 7. PLEBISCITO 1993
// =====================================================================
{
  const s = slide("OSCURO", "Los plebiscitos");
  kicker(s, "PLEBISCITO 2 · 14 DE NOVIEMBRE DE 1993", true);
  title(s, "1993: el ELA gana por solo 38,030 votos");
  barChart(s, ["ELA", "Estadidad", "Independencia"], [826326, 788296, 75620], [OPT.ELA, OPT.EST, OPT.IND], { x: 0.45, y: 1.45, w: 6.6, h: 3.6, max: 1050000, name: "1993", title: "Votos certificados", dark: true });
  T(s, "ELA 48.6 % · Estadidad 46.3 % · Independencia 4.4 %", { x: 0.6, y: 5.15, w: 6.4, h: 0.4, bold: true, color: WHITE });
  T(s, "Porcentajes sobre el total de papeletas (1,700,990).", { x: 0.6, y: 5.55, w: 6.4, h: 0.4, color: SKY });
  ficha(s, [
    ["Gobernador", "Pedro Rosselló (PNP)"],
    ["Opciones", "Cada partido redactó su definición: ELA, estadidad, independencia"],
    ["Líderes", "PNP (Rosselló) · PPD (ELA) · PIP (Rubén Berríos)"],
    ["Participación", "73.5 % de 2,312,912 inscritos"],
    ["Consecuencia", "Sin acción del Congreso; el debate federal se reactiva"],
  ], 7.35, 1.5, 5.4, 0.92, { dark: true, labelW: 1.65 });
  finish(s, {
    title: "Plebiscito de 1993", time: "0:40", dark: true, src: ["alv93", "ep_gob", "ep_vieques", "garrett24"],
    screen: ["Resultados: ELA 48.6 %, estadidad 46.3 %, independencia 4.4 %", "Ficha: gobernador, opciones, líderes, participación, consecuencia"],
    visual: "Gráfica de barras de votos; ficha técnica.",
    notes: `[4:40–5:20 · 40 s] Veintiséis años después, el gobernador Pedro Rosselló, del PNP, celebró una nueva consulta el 14 de noviembre de 1993. Cada partido redactó la definición de su fórmula: el PPD defendió el ELA; el PNP, la estadidad; y el PIP, encabezado por Rubén Berríos, la independencia. El ELA ganó con 48.6 % frente a 46.3 % de la estadidad, una diferencia de apenas 38,030 votos, con 73.5 % de participación. El Congreso no actuó, pero el resultado reavivó el debate que llegaría a Washington en 1998.`,
  });
}

// =====================================================================
// 8. PLEBISCITO 1998
// =====================================================================
{
  const s = slide("CLARO", "Los plebiscitos");
  kicker(s, "PLEBISCITO 3 · 13 DE DICIEMBRE DE 1998");
  title(s, "1998: “Ninguna de las anteriores” supera a todas");
  const cols = [["1", "ELA territorial", 993, "0.1 %", OPT.ELA], ["2", "Libre asociación", 4536, "0.3 %", OPT.LA], ["3", "Estadidad", 728157, "46.5 %", OPT.EST], ["4", "Independencia", 39838, "2.5 %", OPT.IND], ["5", "Ninguna de las anteriores", 787900, "50.3 %", OPT.NIN]];
  cols.forEach((c, i) => {
    const x = 0.6 + i * 2.47, w = 2.3;
    box(s, { x, y: 1.5, w, h: 2.45, fill: { color: PAPER }, line: { color: c[0] === "5" ? RED : PAPER, width: c[0] === "5" ? 2.5 : 0 } }, "Columna " + c[1]);
    box(s, { x, y: 1.5, w, h: 0.14, fill: { color: c[4] } }, "Clave " + c[1]);
    T(s, "Columna " + c[0], { x: x + 0.15, y: 1.72, w: w - 0.3, h: 0.3, color: G3 });
    T(s, c[1], { x: x + 0.15, y: 2.02, w: w - 0.3, h: 0.66, fontSize: 16, bold: true, color: NAVY, valign: "top" });
    T(s, c[3], { x: x + 0.15, y: 2.75, w: w - 0.3, h: 0.6, fontSize: 30, bold: true, color: c[0] === "5" ? RED : NAVY });
    T(s, fmt(c[2]) + " votos", { x: x + 0.15, y: 3.38, w: w - 0.3, h: 0.34, color: G4 });
  });
  ficha(s, [
    ["Gobernador", "Pedro Rosselló (PNP)"],
    ["Contexto", "La Cámara federal aprobó H.R. 856 por 209–208 (marzo de 1998)"],
    ["Controversia", "El PPD rechazó la definición “territorial” del ELA e hizo campaña por la quinta columna"],
    ["Participación", "71.3 % de 2,197,824 inscritos · porcentajes sobre el total de papeletas"],
  ], 0.6, 4.15, 12.15, 0.6, { labelW: 1.9 });
  finish(s, {
    title: "Plebiscito de 1998", time: "0:40", src: ["alv98", "crs13"],
    screen: ["Cinco columnas con porcentajes y votos", "Ficha: gobernador, contexto federal, controversia, participación"],
    visual: "Recreación de las cinco columnas de la papeleta con resultados; ficha técnica.",
    notes: `[5:20–6:00 · 40 s] En marzo de 1998, la Cámara federal aprobó el proyecto Young por 209 a 208 votos, aunque el Senado no lo consideró. En diciembre, el gobierno de Rosselló celebró una consulta de cinco columnas. El PPD rechazó que el ELA se definiera como “territorial” y su liderato hizo campaña por la quinta columna, “Ninguna de las anteriores”, que ganó con 50.3 %. La estadidad obtuvo 46.5 % y la participación fue de 71.3 %. En la práctica, fue un voto de protesta contra el diseño de la papeleta.`,
  });
}

// =====================================================================
// 9. PLEBISCITO 2012
// =====================================================================
{
  const s = slide("OSCURO", "Los plebiscitos");
  kicker(s, "PLEBISCITO 4 · 6 DE NOVIEMBRE DE 2012", true);
  title(s, "2012: dos preguntas y medio millón de blancos");
  s.addImage({ path: A("papeleta2012.jpg"), x: 0.6, y: 1.5, w: 3.6, h: 3.6, altText: "Papeleta modelo del plebiscito de 2012", objectName: "Papeleta 2012" });
  T(s, "Papeleta modelo de 2012 (CEE), reproducida por el CRS (Garrett, 2024).", { x: 0.6, y: 5.15, w: 3.6, h: 0.7, color: SKY, valign: "top" });
  const L = ["P1: ¿mantener el territorio?", "P2: votos válidos", "P2: con blancos"];
  s.addChart(pres.charts.BAR, [
    { name: "No / Estadidad", labels: L, values: [53.97, 61.16, 44.39] },
    { name: "Sí / ELA soberano", labels: L, values: [46.03, 33.34, 24.20] },
    { name: "Independencia", labels: L, values: [0, 5.49, 3.99] },
    { name: "En blanco", labels: L, values: [0, 0, 26.53] },
  ], Object.assign(chartBase(), {
    x: 4.4, y: 1.45, w: 8.45, h: 3.0, barDir: "bar", barGrouping: "stacked", barGapWidthPct: 35, chartColors: [OPT.EST, OPT.LA, OPT.IND, OPT.NIN],
    catAxisOrientation: "maxMin", valAxisHidden: true, valAxisMaxVal: 100, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    catAxisLabelColor: WHITE, catAxisLineShow: false, showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: '[<8]"";0.0"%"', dataLabelColor: WHITE, dataLabelFontBold: true,
    showLegend: true, legendPos: "b", legendColor: WHITE, showTitle: false, objectName: "Gráfica 2012",
  }));
  ficha(s, [
    ["Gobernador", "Luis Fortuño (PNP); consulta junto a las elecciones generales"],
    ["Resultados", "P1: No 54.0 %. P2: estadidad 834,191 votos (61.2 % de los válidos)"],
    ["Participación", "78.2 % · 498,604 respuestas en blanco en la P2"],
    ["Consecuencia", "Legislatura y gobernador García Padilla: “no concluyente”; Congreso asigna $2.5 millones (2014)"],
  ], 4.5, 4.6, 8.25, 0.55, { dark: true, labelW: 1.65 });
  finish(s, {
    title: "Plebiscito de 2012", time: "0:45", dark: true, src: ["alv12", "garrett24"],
    screen: ["Papeleta modelo original de 2012", "Gráfica de las dos preguntas (con y sin votos en blanco)", "Ficha: gobernador, resultados, participación, consecuencia"],
    visual: "Imagen de la papeleta modelo de la CEE (2012) y gráfica de barras apiladas.",
    notes: `[6:00–6:45 · 45 s] En 2012, bajo Luis Fortuño, la consulta coincidió con las elecciones generales y tuvo dos preguntas. En la primera, 54 % dijo que no deseaba mantener la condición territorial. En la segunda, la estadidad obtuvo 834,191 votos, 61.2 % de los votos válidos. Sin embargo, hubo 498,604 respuestas en blanco, que el CRS describe como votos de protesta; si se cuentan, la estadidad baja a 44.4 %. La Legislatura y el gobernador Alejandro García Padilla declararon los resultados “no concluyentes”, y en 2014 el Congreso asignó 2.5 millones de dólares para una futura consulta avalada por el Departamento de Justicia.`,
  });
}

// =====================================================================
// 10. PLEBISCITO 2017
// =====================================================================
{
  const s = slide("CLARO", "Los plebiscitos");
  kicker(s, "PLEBISCITO 5 · 11 DE JUNIO DE 2017");
  title(s, "2017: 97 % por la estadidad, con 23 % de participación");
  s.addImage({ path: A("papeleta2017.jpg"), x: 0.6, y: 1.45, w: 2.65, h: 2.65 * 1496 / 750, altText: "Papeleta modelo del plebiscito de 2017", objectName: "Papeleta 2017" });
  T(s, "Papeleta modelo (CEE, 2017), en Garrett (2017).", { x: 3.35, y: 6.0, w: 2.6, h: 0.75, color: G3, valign: "top" });
  T(s, "97.1 %", { x: 3.5, y: 1.45, w: 2.6, h: 0.9, fontSize: 48, bold: true, color: OPT.EST });
  T(s, "Estadidad · 508,862 votos", { x: 3.5, y: 2.35, w: 2.7, h: 0.6, bold: true, color: NAVY, valign: "top" });
  T(s, "23.2 %", { x: 3.5, y: 3.05, w: 2.6, h: 0.9, fontSize: 48, bold: true, color: RED });
  T(s, "Participación (de 2,260,804 inscritos)", { x: 3.5, y: 3.95, w: 2.7, h: 0.7, bold: true, color: NAVY, valign: "top" });
  T(s, "Libre asociación/independencia: 7,981 (1.5 %) · Territorio actual: 7,048 (1.3 %)", { x: 3.5, y: 4.75, w: 2.7, h: 1.1, color: G4, valign: "top" });
  ficha(s, [
    ["Gobernador", "Ricardo Rosselló (PNP)"],
    ["Base legal", "Ley 7-2017, enmendada tras la objeción federal"],
    ["Reacción federal", "El Departamento de Justicia no avaló la papeleta (13 de abril de 2017)"],
    ["Boicot", "PPD, PIP y otros grupos llamaron a no votar"],
    ["Consecuencia", "Comisión de Igualdad (“Plan Tennessee”, Ley 30-2017)"],
  ], 6.4, 1.5, 6.35, 0.98, { labelW: 1.9 });
  finish(s, {
    title: "Plebiscito de 2017", time: "0:40", src: ["alv17", "garrett17", "garrett24", "ph17"],
    screen: ["Papeleta modelo original de 2017", "Cifras destacadas: 97.1 % estadidad; 23.2 % participación", "Ficha: gobernador, base legal, reacción federal, boicot, consecuencia"],
    visual: "Imagen de la papeleta modelo de la CEE (2017) y cifras destacadas.",
    notes: `[6:45–7:25 · 40 s] En 2017, el gobierno de Ricardo Rosselló intentó usar esos fondos federales. El 13 de abril, el Departamento de Justicia se negó a avalar la papeleta porque excluía el estatus actual; la Legislatura añadió esa opción, pero el PPD, el PIP y otros grupos boicotearon el proceso. El 11 de junio, la estadidad obtuvo 97.1 %, con 508,862 votos; sin embargo, solo participó el 23.2 % de los inscritos. Después, la Ley 30 creó la Comisión de Igualdad, conocida como Plan Tennessee, para gestionar la admisión ante el Congreso.`,
  });
}

// =====================================================================
// 11. PLEBISCITO 2020
// =====================================================================
{
  const s = slide("OSCURO", "Los plebiscitos");
  kicker(s, "PLEBISCITO 6 · 3 DE NOVIEMBRE DE 2020", true);
  title(s, "2020: la primera pregunta de “Sí” o “No”");
  s.addImage({ path: A("papeleta2020.jpg"), x: 0.6, y: 1.5, w: 6.0, h: 6.0 * 906 / 1512, altText: "Papeleta modelo del plebiscito de 2020", objectName: "Papeleta 2020" });
  T(s, "Papeleta de muestra del plebiscito de 2020 (CEE, s.f.).", { x: 0.6, y: 5.15, w: 6.0, h: 0.4, color: SKY });
  const sx = 6.95, sw = 5.8, siW = sw * 0.5252;
  box(s, { x: sx, y: 1.5, w: siW, h: 1.0, fill: { color: OPT.EST } }, "Barra Sí");
  box(s, { x: sx + siW, y: 1.5, w: sw - siW, h: 1.0, fill: { color: OPT.NIN } }, "Barra No");
  T(s, "Sí 52.52 %", { x: sx + 0.15, y: 1.55, w: 2.8, h: 0.5, fontSize: 24, bold: true, color: WHITE });
  T(s, "655,505 votos", { x: sx + 0.15, y: 2.05, w: 2.8, h: 0.36, color: WHITE });
  T(s, "No 47.48 %", { x: sx + siW + 0.15, y: 1.55, w: 2.6, h: 0.5, fontSize: 24, bold: true, color: WHITE });
  T(s, "592,671 votos", { x: sx + siW + 0.15, y: 2.05, w: 2.6, h: 0.36, color: WHITE });
  ficha(s, [
    ["Gobernadora", "Wanda Vázquez (PNP) · Ley 51-2020"],
    ["Pregunta", "¿Admisión inmediata de Puerto Rico como estado?"],
    ["Participación", "≈ 54.7 % (cálculo con datos de la CEE)"],
    ["Reacción federal", "Justicia federal no aprobó la papeleta ni los fondos (julio de 2020)"],
    ["Consecuencia", "Ley 165-2020 y nuevos proyectos en el Congreso (2021–2022)"],
  ], 6.95, 2.75, 5.8, 0.78, { dark: true, labelW: 1.75 });
  finish(s, {
    title: "Plebiscito de 2020", time: "0:40", dark: true, src: ["cee20", "ley51", "ley165", "prr20", "garrett24"],
    screen: ["Papeleta de muestra original de 2020", "Barra de resultados: Sí 52.52 %, No 47.48 %", "Ficha: gobernadora, pregunta, participación, reacción federal, consecuencia"],
    visual: "Imagen de la papeleta oficial de muestra (CEE, 2020) y barra de resultados.",
    notes: `[7:25–8:05 · 40 s] En 2020, bajo la gobernadora Wanda Vázquez, la Ley 51 planteó por primera vez una pregunta de “Sí” o “No” sobre la admisión inmediata como estado, junto a las elecciones generales. Según el informe de la Comisión Estatal de Elecciones, el “Sí” obtuvo 52.52 % y el “No”, 47.48 %. El Departamento de Justicia tampoco aprobó esta papeleta. Aun así, el resultado sirvió de base para la Ley 165 de 2020 y para nuevos proyectos de estatus en el Congreso, incluido el que la Cámara aprobaría en 2022.`,
  });
}

// =====================================================================
// 12. PLEBISCITO 2024
// =====================================================================
{
  const s = slide("CLARO", "Los plebiscitos");
  kicker(s, "PLEBISCITO 7 · 5 DE NOVIEMBRE DE 2024");
  title(s, "2024: tres opciones no territoriales, sin el ELA actual");
  s.addImage({ path: A("papeleta2024.jpg"), x: 0.6, y: 1.45, w: 6.2, h: 6.2 * 898 / 1757, altText: "Papeleta modelo del plebiscito de 2024", objectName: "Papeleta 2024" });
  T(s, "Papeleta modelo de 2024 (CEE, 2024b).", { x: 0.6, y: 4.65, w: 6.2, h: 0.36, color: G3 });
  barChart(s, ["Estadidad", "Libre asociación", "Independencia"], [620782, 313259, 125171], [OPT.EST, OPT.LA, OPT.IND], { x: 6.95, y: 1.4, w: 5.85, h: 2.75, max: 820000, name: "2024", title: "Votos certificados" });
  T(s, "58.61 % · 29.57 % · 11.82 % de los votos válidos", { x: 7.1, y: 4.15, w: 5.6, h: 0.36, bold: true, color: NAVY });
  ficha(s, [
    ["Gobernador", "Pedro Pierluisi (PNP) · Orden Ejecutiva OE-2024-016"],
    ["Validez", "El Tribunal Supremo de Puerto Rico validó la convocatoria"],
    ["Controversia", "Sin ELA territorial; el PPD pidió votar en blanco (181,243 blancos)"],
    ["Participación", "63.61 % de 1,987,317 inscritos · certificado el 17-ene-2025"],
  ], 0.6, 5.1, 12.15, 0.43, { labelW: 1.9 });
  finish(s, {
    title: "Plebiscito de 2024", time: "0:45", src: ["cee24b", "cee25", "tspr24", "metro24", "prr20"].filter((k) => k !== "prr20"),
    screen: ["Papeleta modelo original de 2024", "Gráfica de votos certificados", "Ficha: gobernador, validez judicial, controversia, participación"],
    visual: "Imagen de la papeleta modelo de la CEE (2024) y gráfica de barras.",
    notes: `[8:05–8:50 · 45 s] La séptima consulta, el 5 de noviembre de 2024, la convocó el gobernador Pedro Pierluisi por orden ejecutiva, al amparo de la Ley 165, y el Tribunal Supremo de Puerto Rico la validó. La papeleta reprodujo las opciones del proyecto federal H.R. 8393: libre asociación, estadidad e independencia, sin el ELA territorial; por eso el candidato del PPD llamó a votar en blanco. Según la certificación de la CEE, la estadidad obtuvo 58.61 %; la libre asociación, 29.57 %; y la independencia, 11.82 %. Hubo 181,243 papeletas en blanco y 63.61 % de participación.`,
  });
}

// =====================================================================
// 13–15. LÍDERES
// =====================================================================
function leaderTable(s, rows, x, y, w, rowH, photoW, dark) {
  const head = [{ text: "Líder", options: { bold: true, color: WHITE, fill: { color: dark ? "13366E" : NAVY } } }, { text: "Trayectoria", options: { bold: true, color: WHITE, fill: { color: dark ? "13366E" : NAVY } } }, { text: "Aportación al debate de estatus", options: { bold: true, color: WHITE, fill: { color: dark ? "13366E" : NAVY } } }];
  const c = (t, b) => ({ text: t, options: { color: dark ? WHITE : NAVY, bold: !!b, fontSize: 14 } });
  const tw = w - photoW - 0.1;
  const tbl = [head].concat(rows.map((r) => [c(r[1], true), c(r[2]), c(r[3])]));
  s.addTable(tbl, { x: x + photoW + 0.1, y, w: tw, colW: [tw * 0.24, tw * 0.33, tw * 0.43], rowH: [0.4].concat(rows.map(() => rowH)), fontFace: FONT, fontSize: 14, valign: "middle", margin: [2, 5, 2, 5], border: { type: "solid", pt: 0.75, color: dark ? "2A4A7A" : LINE }, fill: { color: dark ? "102F66" : WHITE }, objectName: "Tabla de líderes" });
  rows.forEach((r, i) => {
    const py = y + 0.4 + i * rowH + 0.03, ph = rowH - 0.06, pw = ph;
    if (r[0]) s.addImage({ path: A(r[0].replace(".jpg", "_sq.jpg")), x: x + photoW - pw, y: py, w: pw, h: ph, altText: r[1], objectName: "Retrato " + r[1] });
    else { box(s, { x: x + photoW - pw, y: py, w: pw, h: ph, fill: { color: dark ? "13366E" : PAPER } }, "Sin foto"); T(s, r[4] || "", { x: x + photoW - pw, y: py, w: pw, h: ph, fontSize: 16, bold: true, color: dark ? SKY : G3, align: "center", valign: "middle" }); }
  });
}
{
  const s = slide("CLARO", "Líderes");
  kicker(s, "LÍDERES DEL MOVIMIENTO ESTADISTA");
  title(s, "Estadidad: del precursor Ferré a la petición de 2026");
  leaderTable(s, [
    ["ferre.jpg", "Luis A. Ferré", "Gobernador 1969–1973", "Precursor: Estadistas Unidos (1967) y fundación del PNP"],
    ["romero.jpg", "Carlos Romero Barceló", "Gobernador 1977–1985; comisionado 1993–2001", "Cofundador del PNP; alcalde de San Juan 1969–1976"],
    ["prossello.jpg", "Pedro Rosselló González", "Gobernador 1993–2001", "Convocó los plebiscitos de 1993 y 1998"],
    ["fortuno.jpg", "Luis Fortuño", "Comisionado 2005–2009; gobernador 2009–2013", "Gobernaba durante la consulta de 2012"],
    ["rrossello.jpg", "Ricardo Rosselló", "Gobernador 2017–2019", "Consulta de 2017 y Comisión de Igualdad"],
    ["pierluisi.jpg", "Pedro Pierluisi", "Comisionado 2009–2017; gobernador 2021–2025", "Autor de H.R. 2499 (2010); convocó la consulta de 2024"],
    ["gonzalez.jpg", "Jenniffer González Colón", "Comisionada 2017–2025; gobernadora desde 2025", "Apoyó H.R. 8393 (2022); petición de admisión (2026)"],
  ], 0.6, 1.45, 12.15, 0.68, 0.72);
  finish(s, {
    title: "Principales líderes del movimiento estadista", time: "0:40", src: ["ep_ferre", "ep_gob", "garrett24", "metro26"],
    screen: ["Tabla de siete líderes con fotografía, trayectoria y aportación"],
    visual: "Tabla de líderes con retratos (créditos en las notas y en el documento de entrega).",
    notes: `[8:50–9:30 · 40 s] Pasemos a los líderes. En el movimiento estadista, Luis A. Ferré es el precursor moderno: tras organizar Estadistas Unidos en 1967, fundó el PNP. Carlos Romero Barceló, cofundador del partido, gobernó de 1977 a 1985. Pedro Rosselló convocó los plebiscitos de 1993 y 1998; Luis Fortuño gobernaba durante el de 2012; Ricardo Rosselló, durante el de 2017; y Pedro Pierluisi convocó el de 2024. Jenniffer González apoyó en el Congreso el proyecto H.R. 8393 y, como gobernadora, firmó en 2026 la petición formal de admisión.

Créditos de imágenes (no se leen en voz alta): Ferré, Gobierno de PR (1969, DP); Romero Barceló, DP; P. Rosselló, Gobierno de PR (1993, DP); Fortuño, Pierluisi y González, Cámara de Representantes de EE. UU. (DP); R. Rosselló, World Travel & Tourism Council (2019, CC BY-SA 4.0); todas vía Wikimedia Commons o unitedstates/images.`,
  });
}
{
  const s = slide("OSCURO", "Líderes");
  kicker(s, "LÍDERES DEL MOVIMIENTO ESTADOLIBRISTA", true);
  title(s, "Estadolibrismo: del arquitecto del ELA a sus reformistas");
  leaderTable(s, [
    ["munoz.jpg", "Luis Muñoz Marín", "Fundó el PPD (1938); gobernador 1949–1965", "Arquitecto del ELA (1952); defendió el ELA en 1967"],
    ["sanchezvilella.jpg", "Roberto Sánchez Vilella", "Gobernador 1965–1969", "Gobernador durante el plebiscito de 1967"],
    ["hernandezcolon.jpg", "Rafael Hernández Colón", "Gobernador 1973–1977 y 1985–1993", "“Nuevo Pacto”; en 1991 buscó una consulta avalada por el Congreso"],
    ["calderon.jpg", "Sila María Calderón", "Gobernadora 2001–2005", "Primera mujer gobernadora; gobernó por el PPD"],
    ["acevedo.jpg", "Aníbal Acevedo Vilá", "Comisionado 2001–2005; gobernador 2005–2009", "Impulsó el “ELA soberano” (2007–2008), base de la libre asociación"],
    ["garciapadilla.jpg", "Alejandro García Padilla", "Gobernador 2013–2017", "Respaldó declarar “no concluyente” el resultado de 2012"],
  ], 0.6, 1.45, 12.15, 0.75, 0.8, true);
  T(s, "Desde 1993, el PPD no ha respaldado ninguna consulta: sostiene que el PNP le impone la definición del ELA.", { x: 0.6, y: 6.42, w: 12.1, h: 0.4, italic: true, color: SKY });
  finish(s, {
    title: "Principales líderes del movimiento estadolibrista", time: "0:40", dark: true, src: ["ep_munoz", "ep_rhc", "ep_gob", "nga_acevedo", "nga_sv", "wk_sob", "garrett24"],
    screen: ["Tabla de seis líderes con fotografía, trayectoria y aportación", "Nota sobre la posición del PPD ante las consultas desde 1993"],
    visual: "Tabla de líderes con retratos.",
    notes: `[9:30–10:10 · 40 s] En el estadolibrismo, Muñoz Marín fundó el PPD en 1938 y fue el arquitecto del ELA. Sánchez Vilella gobernaba durante el plebiscito de 1967. Hernández Colón propuso el “Nuevo Pacto” y, en 1991, buscó una consulta avalada por el Congreso. Sila María Calderón fue la primera mujer gobernadora. Acevedo Vilá impulsó en 2007 y 2008 el ELA soberano, antecedente de la libre asociación, y García Padilla respaldó declarar no concluyente el resultado de 2012. Desde 1993, el PPD no ha respaldado ninguna consulta: sostiene que el PNP le impone la definición del ELA.

Créditos de imágenes (no se leen en voz alta): Muñoz Marín, M. S. Trikosko (1960, Biblioteca del Congreso, DP); Sánchez Vilella (1958, DP); Hernández Colón, Gobierno de PR (1973, DP); Calderón, R. D. Ward, Departamento de Defensa (2001, DP); Acevedo Vilá, Cámara de Representantes de EE. UU. (DP); García Padilla, retrato oficial (DP); vía Wikimedia Commons.`,
  });
}
{
  const s = slide("CLARO", "Líderes");
  kicker(s, "INDEPENDENTISMO Y LIBRE ASOCIACIÓN");
  title(s, "Soberanía: independencia plena o pacto de asociación");
  leaderTable(s, [
    ["albizu.jpg", "Pedro Albizu Campos", "Partido Nacionalista", "Precursor; insurrección de 1950. No participó en plebiscitos"],
    ["concepcion.jpg", "Gilberto Concepción de Gracia", "Fundó el PIP (1946)", "Senador en 1952 y 1956"],
    ["berrios.jpg", "Rubén Berríos Martínez", "Presidente del PIP", "Desobediencia civil en Culebra (1971) y Vieques"],
    ["martin.jpg", "Fernando Martín", "Dirigente del PIP", "Candidato a gobernador; senador"],
    ["mls.jpg", "María de Lourdes Santiago", "Vicepresidenta del PIP", "Primera senadora del PIP (2004)"],
    ["dalmau.jpg", "Juan Dalmau Ramírez", "Candidato a gobernador", "30.77 % en 2024"],
  ], 0.6, 1.45, 7.6, 0.78, 0.78);
  box(s, { x: 8.45, y: 1.45, w: 4.3, h: 5.15, fill: { color: PAPER } }, "Libre asociación");
  T(s, "LIBRE ASOCIACIÓN", { x: 8.65, y: 1.55, w: 3.9, h: 0.32, bold: true, charSpacing: 2, color: OPT.LA === "" ? BLUE : "8A6D0E" });
  T(s, [
    { text: "Opción en 1998 (0.3 %), 2012 (“ELA soberano”, 33.3 %) y 2024 (29.57 %).", options: { bullet: true, breakLine: true } },
    { text: "Origen: Aníbal Acevedo Vilá (PPD) la impulsó como “ELA soberano” en 2007–2008; luego, el Movimiento Unión Soberanista y ALAS.", options: { bullet: true, breakLine: true } },
    { text: "El PIP no la ha defendido: busca la independencia plena. Solo hay expresiones de Rubén Berríos.", options: { bullet: true, breakLine: true } },
    { text: "Diferencia: ambas son soberanas; la libre asociación mantiene un pacto con EE. UU.", options: { bullet: true } },
  ], { x: 8.65, y: 1.95, w: 3.95, h: 4.5, color: NAVY, valign: "top", paraSpaceAfter: 8 });
  finish(s, {
    title: "Líderes del independentismo y de la libre asociación", time: "0:45", src: ["ep_1950", "ep_gcg", "ep_vieques", "wk_martin", "wk_mls", "cee24g", "wk_sob", "wk_mus", "wapa13"],
    screen: ["Tabla de seis líderes independentistas", "Recuadro de libre asociación: votos, origen en el PPD, posición del PIP y diferencias"],
    visual: "Tabla de líderes con retratos (las fotografías de Concepción de Gracia y Berríos fueron aportadas por el estudiante).",
    notes: `[10:10–10:55 · 45 s] En el independentismo distingo precursores y participantes. Pedro Albizu Campos, del Partido Nacionalista, encabezó la insurrección de 1950 y no participó en plebiscitos. Gilberto Concepción de Gracia fundó el PIP en 1946. Rubén Berríos lo presidió durante décadas y practicó la desobediencia civil en Culebra y Vieques. Fernando Martín y María de Lourdes Santiago han sido legisladores del partido, y Juan Dalmau obtuvo 30.77 % en 2024. La libre asociación, en cambio, no la ha defendido el PIP, que aspira a la independencia plena; la impulsó Acevedo Vilá como ELA soberano en 2007 y 2008, y luego el Movimiento Unión Soberanista y ALAS.

Créditos de imágenes (no se leen en voz alta): Albizu Campos (c. 1916, DP); F. Martín, Robbs237 (2023, CC BY-SA 4.0); M. de L. Santiago y J. Dalmau, Senado de Puerto Rico (DP); vía Wikimedia Commons. G. Concepción de Gracia y R. Berríos Martínez: fotografías aportadas por el estudiante para uso educativo; fuente original no identificada.`,
  });
}

// =====================================================================
// 16. COMPARACIÓN: TABLA
// =====================================================================
{
  const s = slide("OSCURO", "Comparación");
  kicker(s, "COMPARACIÓN HISTÓRICA · TABLA", true);
  title(s, "Siete consultas, siete papeletas distintas");
  const H = (t) => ({ text: t, options: { bold: true, color: NAVY, fill: { color: SKY } } });
  const c = (t, col) => ({ text: t, options: { color: WHITE, bold: !!col } });
  const data = [
    ["1967", "23 jul.", "Sánchez Vilella", "ELA, estadidad, independencia", "ELA", "60.4 %", "≈ 66 %"],
    ["1993", "14 nov.", "P. Rosselló", "ELA, estadidad, independencia", "ELA", "48.6 %*", "73.5 %"],
    ["1998", "13 dic.", "P. Rosselló", "5 columnas, con “Ninguna”", "Ninguna", "50.3 %*", "71.3 %"],
    ["2012", "6 nov.", "Fortuño", "2 preguntas (territorio; no territoriales)", "No / Estadidad", "54.0 % / 61.2 %", "78.2 %"],
    ["2017", "11 jun.", "R. Rosselló", "Estadidad, LA/independencia, territorio", "Estadidad", "97.1 %", "23.2 %"],
    ["2020", "3 nov.", "Vázquez", "Estadidad: Sí o No", "Sí", "52.5 %", "≈ 54.7 %"],
    ["2024", "5 nov.", "Pierluisi", "Libre asociación, estadidad, independencia", "Estadidad", "58.6 %", "63.6 %"],
  ];
  const rows = [[H("Año"), H("Fecha"), H("Gobernador"), H("Alternativas"), H("Ganadora"), H("% ganadora"), H("Participación")]].concat(data.map((d) => d.map((v, j) => c(v, j === 0 || j === 4))));
  s.addTable(rows, { x: 0.6, y: 1.45, w: 12.15, colW: [0.8, 1.05, 1.75, 3.95, 1.55, 1.75, 1.3], rowH: 0.56, fontFace: FONT, fontSize: 14, valign: "middle", margin: [2, 5, 2, 5], border: { type: "solid", pt: 0.75, color: "2A4A7A" }, fill: { color: "102F66" }, objectName: "Tabla comparativa" });
  T(s, "* Sobre el total de papeletas; los demás, sobre votos válidos. Las preguntas, opciones, boicots y el trato de los votos en blanco difieren entre consultas.", { x: 0.6, y: 6.05, w: 12.1, h: 0.75, italic: true, color: SKY, valign: "top" });
  finish(s, {
    title: "Comparación histórica: tabla de los siete plebiscitos", time: "0:40", dark: true, src: ["alv67", "alv93", "alv98", "alv12", "alv17", "cee20", "cee25", "wk67"],
    screen: ["Tabla comparativa con año, fecha, gobernador, alternativas, ganadora, porcentaje y participación", "Advertencia metodológica"],
    visual: "Tabla comparativa de todos los plebiscitos (requerida).",
    notes: `[10:55–11:35 · 40 s] Esta tabla reúne las siete consultas. Ganó el ELA en 1967 y 1993, “Ninguna de las anteriores” en 1998 y la estadidad o el “Sí” desde 2012. Pero hay que leerla con cautela: cambiaron las preguntas, las opciones, los boicots y la forma de contar los votos en blanco. Por ejemplo, los porcentajes de 1993 y 1998 se calculan sobre el total de papeletas, y en 2012 hubo dos preguntas. Comparar porcentajes sin esas precisiones produce conclusiones engañosas.`,
  });
}

// =====================================================================
// 17. COMPARACIÓN: GRÁFICAS
// =====================================================================
{
  const s = slide("CLARO", "Comparación");
  kicker(s, "COMPARACIÓN HISTÓRICA · GRÁFICAS");
  title(s, "Tendencias: auge estadista y participación desigual");
  const yrs = ["1967", "1993", "1998", "2012", "2017", "2020", "2024"];
  const ser = [
    ["Estadidad / Sí", [38.98, 46.64, 46.63, 61.16, 97.13, 52.52, 58.61]],
    ["ELA / territorio", [60.41, 48.89, 0.06, 0, 1.35, 0, 0]],
    ["Independencia", [0.60, 4.47, 2.55, 5.49, 0, 0, 11.82]],
    ["Libre asociación**", [0, 0, 0.29, 33.34, 1.52, 0, 29.57]],
    ["Ninguna / No", [0, 0, 50.46, 0, 0, 47.48, 0]],
  ];
  s.addChart(pres.charts.BAR, ser.map((x) => ({ name: x[0], labels: yrs, values: x[1] })), Object.assign(chartBase(), {
    x: 0.45, y: 1.4, w: 7.1, h: 5.0, barDir: "col", barGrouping: "percentStacked", barGapWidthPct: 40, chartColors: [OPT.EST, OPT.ELA, OPT.IND, OPT.LA, OPT.NIN],
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, catAxisLabelColor: NAVY,
    showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: '[<9]"";0"%"', dataLabelColor: WHITE, dataLabelFontBold: true,
    showLegend: true, legendPos: "b", legendColor: NAVY, showTitle: true, title: "Resultados (% de votos válidos)", titleColor: NAVY, objectName: "Gráfica resultados",
  }));
  s.addChart(pres.charts.LINE, [{ name: "Participación", labels: yrs, values: [66.3, 73.5, 71.3, 78.2, 23.2, 54.7, 63.6] }], Object.assign(chartBase(), {
    x: 7.75, y: 1.4, w: 5.1, h: 4.1, chartColors: [RED], lineSize: 3, lineDataSymbol: "circle", lineDataSymbolSize: 9,
    valAxisMinVal: 0, valAxisMaxVal: 100, valAxisHidden: true, valGridLine: { color: "E3E7ED", size: 0.75 }, catGridLine: { style: "none" }, catAxisLabelColor: NAVY,
    showValue: true, dataLabelPosition: "t", dataLabelFormatCode: '0"%"', dataLabelColor: NAVY,
    showLegend: false, showTitle: true, title: "Participación electoral (%)", titleColor: NAVY, objectName: "Gráfica participación",
  }));
  T(s, "** Incluye “ELA soberano” (2012) y la opción combinada con independencia (2017). 2012: segunda pregunta. 1967 y 2020: participación aproximada.", { x: 7.85, y: 5.55, w: 4.9, h: 1.25, color: G3, valign: "top" });
  finish(s, {
    title: "Comparación histórica: gráficas de resultados y participación", time: "0:40", src: ["alv67", "alv93", "alv98", "alv12", "alv17", "cee20", "cee25", "wk67", "garrett24"],
    screen: ["Gráfica de barras apiladas de resultados por año", "Gráfica de línea de participación electoral", "Notas metodológicas"],
    visual: "Gráfica de barras comparativa y gráfica de evolución de la participación (requeridas).",
    notes: `[11:35–12:15 · 40 s] Las gráficas muestran dos tendencias. Primero, la estadidad pasó de 39 % en 1967 a ser la opción más votada desde 2012; en votos absolutos, alcanzó su máximo en 2012, con 834,191. Segundo, la participación cayó de 78 % en 2012 a 23 % en el boicot de 2017, y se recuperó cuando las consultas coincidieron con elecciones generales. En 2024, la libre asociación y la independencia sumaron 41 % de los votos válidos, la cifra más alta registrada por las opciones soberanistas.`,
  });
}

// =====================================================================
// 18. CONGRESO Y SITUACIÓN ACTUAL
// =====================================================================
{
  const s = slide("OSCURO", "Congreso");
  kicker(s, "EL CONGRESO DE EE. UU. Y LA SITUACIÓN ACTUAL", true);
  title(s, "La decisión final está en Washington");
  box(s, { x: 0.6, y: 1.45, w: 5.2, h: 5.15, fill: { color: "102F66" } }, "Marco jurídico");
  T(s, "MARCO JURÍDICO", { x: 0.8, y: 1.55, w: 4.8, h: 0.32, bold: true, charSpacing: 2, color: SKY });
  T(s, [
    { text: "Art. IV, § 3: el Congreso gobierna los territorios y admite estados.", options: { bullet: true, breakLine: true } },
    { text: "Downes v. Bidwell (1901): un Tribunal Supremo dividido (5–4) creó la doctrina del territorio no incorporado.", options: { bullet: true, breakLine: true } },
    { text: "Sánchez Valle (2016): la fuente última del poder de Puerto Rico es el Congreso.", options: { bullet: true, breakLine: true } },
    { text: "PROMESA (2016): Junta de Supervisión Fiscal.", options: { bullet: true, breakLine: true } },
    { text: "Plebiscitos locales: no vinculantes.", options: { bullet: true } },
  ], { x: 0.8, y: 1.95, w: 4.85, h: 4.7, color: WHITE, valign: "top", paraSpaceAfter: 8 });
  const votes = [["1998", "H.R. 856", 209, 208], ["2010", "H.R. 2499", 223, 169], ["2022", "H.R. 8393", 233, 191]];
  T(s, "VOTACIONES EN LA CÁMARA (EL SENADO NO VOTÓ)", { x: 6.15, y: 1.45, w: 6.6, h: 0.32, bold: true, charSpacing: 1, color: SKY });
  votes.forEach((v, i) => {
    const y = 1.9 + i * 0.75, BW = 4.6, yw = BW * v[2] / (v[2] + v[3]);
    T(s, v[0] + " · " + v[1], { x: 6.15, y, w: 2.0, h: 0.5, bold: true, color: WHITE, valign: "middle" });
    box(s, { x: 8.15, y: y + 0.06, w: yw, h: 0.4, fill: { color: OPT.EST } }, "A favor " + v[0]);
    box(s, { x: 8.15 + yw, y: y + 0.06, w: BW - yw, h: 0.4, fill: { color: OPT.NIN } }, "En contra " + v[0]);
    T(s, v[2] + "–" + v[3], { x: 8.25, y: y + 0.06, w: 1.5, h: 0.4, bold: true, color: WHITE, valign: "middle" });
  });
  box(s, { x: 6.15, y: 4.3, w: 6.6, h: 1.25, fill: { color: "102F66" } }, "Obstáculos");
  T(s, [{ text: "Obstáculos: ", options: { bold: true, color: SKY } }, { text: "falta de acuerdo sobre las opciones de la papeleta, prioridades partidistas en el Congreso y la crisis fiscal bajo PROMESA." }], { x: 6.35, y: 4.35, w: 6.25, h: 1.15, color: WHITE, valign: "middle" });
  box(s, { x: 6.15, y: 5.7, w: 6.6, h: 0.9, fill: { color: RED } }, "Actualidad");
  T(s, "Octubre de 2026: la gobernadora firmó la RC 66-2026, que solicita la admisión. No obliga al Congreso.", { x: 6.35, y: 5.7, w: 6.25, h: 0.9, bold: true, color: WHITE, valign: "middle" });
  finish(s, {
    title: "Papel del Congreso de EE. UU. y situación actual", time: "0:45", dark: true, src: ["const", "downes", "sanchezvalle", "promesa", "crs13", "garrett24", "metro26"],
    screen: ["Marco jurídico: art. IV § 3, Downes v. Bidwell, Sánchez Valle, PROMESA, carácter no vinculante", "Votaciones en la Cámara (1998, 2010, 2022)", "Obstáculos y situación de 2026"],
    visual: "Barras de votaciones de la Cámara federal; recuadros de marco jurídico y actualidad.",
    notes: `[12:15–13:00 · 45 s] Todo converge en Washington. La Constitución federal da al Congreso poder sobre los territorios y la facultad de admitir estados; por eso, las consultas locales no son vinculantes. La condición de territorio no incorporado no la fijó el Congreso: surgió de decisiones divididas del Tribunal Supremo, como Downes contra Bidwell, de 1901. Y en Sánchez Valle, de 2016, el Tribunal concluyó que la fuente última de la autoridad de Puerto Rico es el Congreso. La Cámara aprobó proyectos en 1998, 2010 y 2022, pero el Senado nunca los votó. En octubre de 2026, la gobernadora firmó una nueva solicitud de admisión.`,
  });
}

// =====================================================================
// 19. CONCLUSIÓN
// =====================================================================
{
  const s = slide("CLARO", "Conclusión");
  kicker(s, "CONCLUSIÓN");
  title(s, "Preferencias cambiantes, decisión pendiente");
  const f = [
    ["De 60 % a la exclusión", "El ELA ganó en 1967 y quedó fuera de la papeleta en 2024."],
    ["Estadidad al frente", "Opción individual más votada desde 2012, sin mayoría indiscutible del electorado."],
    ["Soberanismo en alza", "Libre asociación e independencia: 41 % de los votos válidos en 2024."],
    ["Llave en el Congreso", "Ninguna consulta ha sido vinculante; el Senado no ha votado."],
  ];
  f.forEach((x, i) => {
    const X = 0.6 + (i % 2) * 3.15, Y = 1.5 + Math.floor(i / 2) * 2.3;
    box(s, { x: X, y: Y, w: 3.0, h: 2.15, fill: { color: PAPER } }, "Hallazgo " + (i + 1));
    T(s, String(i + 1), { x: X + 0.15, y: Y + 0.1, w: 0.5, h: 0.5, fontSize: 26, bold: true, color: RED });
    T(s, x[0], { x: X + 0.15, y: Y + 0.6, w: 2.75, h: 0.4, fontSize: 17, bold: true, color: NAVY });
    T(s, x[1], { x: X + 0.15, y: Y + 1.0, w: 2.75, h: 1.1, color: G4, valign: "top" });
  });
  box(s, { x: 6.95, y: 1.5, w: 5.8, h: 4.45, fill: { color: NAVY } }, "Reflexión");
  T(s, "MI POSTURA", { x: 7.2, y: 1.7, w: 4, h: 0.32, bold: true, charSpacing: 2, color: SKY });
  T(s, "Una solución estable requeriría un proceso acordado con el Congreso, con definiciones aceptadas por todas las partes, alternativas constitucionalmente viables y una participación amplia. Sin esas condiciones, como en 1998, 2012 y 2017, los resultados se disputaron.", { x: 7.2, y: 2.15, w: 5.35, h: 3.6, fontSize: 19, color: WHITE, valign: "top" });
  box(s, { x: 6.95, y: 6.05, w: 5.8, h: 0.7, fill: { color: RED } }, "Preguntas");
  T(s, "¿Preguntas?", { x: 7.2, y: 6.05, w: 5.4, h: 0.7, fontSize: 22, bold: true, color: WHITE, valign: "middle" });
  finish(s, {
    title: "Conclusión", time: "1:45", src: ["alv67", "cee25", "garrett24"],
    screen: ["Cuatro hallazgos", "Postura fundamentada sobre el futuro", "Invitación a preguntas"],
    visual: "Tarjetas de hallazgos y recuadro de reflexión.",
    notes: `[13:00–14:45 · 1 min 45 s] Para concluir, sintetizo cuatro hallazgos. Primero, las preferencias han cambiado: el ELA pasó de ganar con 60 % en 1967 a quedar excluido de la papeleta en 2024, mientras la estadidad es la opción individual más votada desde 2012. Segundo, ningún resultado ha sido indiscutible: boicots, votos en blanco y papeletas distintas han permitido lecturas opuestas del mismo plebiscito. Tercero, el apoyo a la libre asociación y a la independencia en 2024 muestra que el debate ya no es solo entre ELA y estadidad. Y cuarto, la decisión final no está en San Juan, sino en el Congreso, que hasta hoy no ha aprobado un proceso vinculante.

Mi postura es que el futuro dependerá menos de una nueva consulta local que de un proceso acordado entre Puerto Rico y el Congreso: con definiciones aceptadas por todas las partes, alternativas constitucionalmente viables y una participación amplia que legitime el resultado. La evidencia lo sostiene: cuando faltaron esas condiciones, como en 1998, 2012 y 2017, los resultados se disputaron y el Congreso no actuó. Mientras eso no ocurra, los plebiscitos seguirán siendo, sobre todo, termómetros de la opinión pública. Muchas gracias; con gusto contestaré sus preguntas.`,
  });
}

// =====================================================================
// 20+. REFERENCIAS (APA 7)
// =====================================================================
// paginación por líneas estimadas (14 pt, columna de 5.95 in)
const est = (r) => Math.ceil(r.parts.map((p) => p[0]).join("").length / 74) + Math.ceil(r.url.length / 58) + 0.35;
// reparto equilibrado en 6 columnas (3 diapositivas): mínima capacidad que permite 6 columnas
const NC = 8;
const pack = (cap) => { const cs = []; let cur = [], used = 0; REFS.forEach((r) => { const l = est(r); if (used + l > cap && cur.length) { cs.push(cur); cur = []; used = 0; } cur.push(r); used += l; }); if (cur.length) cs.push(cur); return cs; };
let cap = 10; while (pack(cap).length > NC) cap += 0.1;
const cols = pack(cap);
console.log("columnas:", cols.map((c) => c.reduce((t, r) => t + est(r), 0).toFixed(1)).join(" | "));
const pages = []; for (let i = 0; i < cols.length; i += 2) pages.push([cols[i], cols[i + 1] || []]);
pages.forEach((pg, pi) => {
  const s = slide("CLARO", "Referencias");
  title(s, "Referencias" + (pages.length > 1 ? ` (${pi + 1} de ${pages.length})` : ""));
  pg.forEach((list, ci) => {
    if (!list.length) return;
    const runs = [];
    list.forEach((r, k) => {
      r.parts.forEach((p) => runs.push({ text: p[0], options: { italic: !!p[1] } }));
      runs.push({ text: r.url, options: { hyperlink: { url: r.url }, color: BLUE, breakLine: k < list.length - 1 } });
    });
    T(s, runs, { x: 0.6 + ci * 6.2, y: 1.35, w: 5.95, h: 5.6, color: NAVY, valign: "top", paraSpaceAfter: 4, objectName: "Referencias APA " + (pi + 1) + "-" + (ci + 1) });
  });
  const notes = pi === 0 ? `[14:45–15:00 · 15 s] Estas son las fuentes, en formato APA, séptima edición. Priorizan documentos de la Comisión Estatal de Elecciones, informes del Servicio de Investigación del Congreso, legislación y jurisprudencia. Los enlaces están activos.` : `(Continuación de las referencias; no requiere exposición oral.)`;
  s.addNotes(notes + "\n\nLista completa:\n" + pg.flat().map(full).join("\n"));
  DOC.push({ n: DOC.length + 1, title: "Referencias" + (pages.length > 1 ? ` (${pi + 1} de ${pages.length})` : ""), screen: ["Lista de referencias en APA 7 con enlaces"], visual: "Texto con sangría francesa y enlaces activos.", notes, time: pi === 0 ? "0:15" : "0:00", cites: "—" });
});

// ---------- verificación de correspondencia ----------
const uncited = REFS.filter((r) => !CITED.has(r.key)).map((r) => r.key);
if (uncited.length) throw new Error("Referencias sin cita en las diapositivas: " + uncited.join(", "));

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  // post-proceso: sangría francesa en referencias, fuente residual de gráficas, sin entradas de carpeta
  const JSZip = require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  for (const k of Object.keys(zip.files)) {
    if (/^ppt\/slides\/slide\d+\.xml$/.test(k)) {
      let x = await zip.file(k).async("string");
      if (x.includes('name="Referencias APA')) {
        x = x.replace(/(<p:cNvPr id="\d+" name="Referencias APA[\s\S]*?<\/p:sp>)/g, (sp) => sp.replace(/<a:pPr([^>]*?)indent="0" marL="0"/g, '<a:pPr$1indent="-274320" marL="274320"').replace(/<a:p><a:r>/g, '<a:p><a:pPr marL="274320" indent="-274320"/><a:r>'));
        zip.file(k, x);
      }
      if (x.includes('<a:buChar')) zip.file(k, (await zip.file(k).async("string")).replace(/<a:buFont [^>]*\/>/g, "").replace(/<a:buChar /g, '<a:buFont typeface="Calibri"/><a:buChar '));
    }
    if (/^ppt\/charts\/chart\d+\.xml$/.test(k)) zip.file(k, (await zip.file(k).async("string")).replace(/<a:latin typeface="Arial"/g, '<a:latin typeface="+mn-lt"'));
    if (/^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(k)) zip.file(k, (await zip.file(k).async("string")).replace(/<a:buChar char="»"\/>/g, "<a:buChar char=\"•\"/>").replace(/<a:buFont typeface="Arial"[^>]*\/>/g, '<a:buFont typeface="Calibri"/>'));
  }
  const out = new JSZip();
  for (const k of Object.keys(zip.files)) if (!zip.files[k].dir) out.file(k, await zip.file(k).async("uint8array"), { createFolders: false });
  fs.writeFileSync(OUT, await out.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  fs.writeFileSync("slides.json", JSON.stringify({ slides: DOC, refs: REFS.map((r) => ({ parts: r.parts, url: r.url })) }, null, 1));
  const words = DOC.reduce((a, d) => a + d.notes.replace(/\[[^\]]*\]/g, "").split(/\n\nCréditos de imágenes[\s\S]*$/)[0].split(/\s+/).filter(Boolean).length, 0);
  console.log("OK", OUT, "diapositivas:", DOC.length, "referencias:", REFS.length, "palabras del guion:", words);
})();
