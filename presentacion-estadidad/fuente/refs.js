// Referencias en APA 7.ª edición (orden alfabético). Cada entrada: partes [texto, cursiva] + url.
// Cada cita en el texto de las diapositivas corresponde a una de estas entradas (y viceversa).
const REFS = [
  { key: "alvarez-a", cite: "Álvarez Rivera, s.f.-a", parts: [["Álvarez Rivera, M. (s.f.-a). ", false], ["[Resumen de resultados del plebiscito de estatus de 1993]", false], [". Elections in Puerto Rico. ", false]], url: "https://www.electionspuertorico.org/1993/summary.html" },
  { key: "alvarez-b", cite: "Álvarez Rivera, s.f.-b", parts: [["Álvarez Rivera, M. (s.f.-b). ", false], ["[Resumen de resultados del plebiscito de estatus de 1998]", false], [". Elections in Puerto Rico. ", false]], url: "https://www.electionspuertorico.org/1998/summary.html" },
  { key: "alvarez-c", cite: "Álvarez Rivera, s.f.-c", parts: [["Álvarez Rivera, M. (s.f.-c). ", false], ["[Biografía de Luis A. Ferré]", false], [". Elections in Puerto Rico. ", false]], url: "https://electionspuertorico.org/referencia/laf_en.html" },
  { key: "cee-2021", cite: "CEE, 2021", parts: [["Comisión Estatal de Elecciones de Puerto Rico. (2021). ", false], ["Certificación final enmendada: Plebiscito 2020", true], [". Senado de Puerto Rico. ", false]], url: "https://www.senado.pr.gov/document_vault/agency_reports/2028/document/CEE%20-%20Certificaci%C3%B3n%20Final%20Enmendada%20Plebiscito%202020.pdf" },
  { key: "cee-2025", cite: "CEE, 2025", parts: [["Comisión Estatal de Elecciones de Puerto Rico. (2025). ", false], ["Plebiscito para la definición final del estatus político de Puerto Rico 2024: Resultados", true], [". ", false]], url: "https://elecciones2024.ceepur.org/Plebiscito_2024_122/index.html" },
  { key: "garrett", cite: "Garrett, 2024", parts: [["Garrett, R. S. (2024). ", false], ["Political status of Puerto Rico: Brief background and recent developments for Congress", true], [" (CRS Report No. R44721). Congressional Research Service. ", false]], url: "https://www.everycrsreport.com/reports/R44721.html" },
  { key: "jibaro", cite: "Jíbaro, s.f.", parts: [["Jíbaro. (s.f.). En ", false], ["Encyclopedia.com", true], [". ", false]], url: "https://www.encyclopedia.com/humanities/encyclopedias-almanacs-transcripts-and-maps/jibaro" },
  { key: "ley165", cite: "Ley Núm. 165, 2020", parts: [["Ley para Implementar la Petición de Estadidad del Plebiscito de 2020, Ley Núm. 165 de 2020 (P.R.). ", false]], url: "https://bvirtualogp.pr.gov/ogp/Bvirtual/leyesreferencia/PDF/165-2020.pdf" },
  { key: "ph-sf", cite: "Primera Hora, s.f.", parts: [["Primera Hora. (s.f.). Así han sido los resultados de la estadidad en todos los plebiscitos. ", false]], url: "https://www.primerahora.com/noticias/gobierno-politica/notas/asi-han-sido-los-resultados-de-la-estadidad-en-todos-los-plebiscitos/" },
  { key: "ph-2017", cite: "Primera Hora, 2017", parts: [["Primera Hora. (2017). Gobernador convierte en ley el «Plan Tennessee». ", false]], url: "https://www.primerahora.com/noticias/gobierno-politica/notas/gobernador-convierte-en-ley-el-plan-tennessee/" },
  { key: "ph-2025", cite: "Primera Hora, 2025", parts: [["Primera Hora. (2025). CEE certifica a la estadidad como la fórmula ganadora del plebiscito. ", false]], url: "https://www.primerahora.com/noticias/gobierno-politica/notas/cee-certifica-a-la-estadidad-como-la-formula-ganadora-del-plebiscito/" },
  { key: "prsa", cite: "Puerto Rico Status Act, 2022", parts: [["Puerto Rico Status Act, H.R. 8393, 117th Cong. (2022). ", false]], url: "https://www.congress.gov/bill/117th-congress/house-bill/8393" },
  { key: "romero", cite: "Romero-Barceló, 1976", parts: [["Romero-Barceló, C. (1976). ", false], ["La estadidad es para los pobres", true], [" (3.ª ed.). Open Library. ", false]], url: "https://openlibrary.org/books/OL2349933M" },
  { key: "tspr", cite: "Tribunal Supremo de Puerto Rico, 2024", parts: [["Tribunal Supremo de Puerto Rico. (2024). ", false], ["2024 TSPR 95", true], [". ", false]], url: "https://dts.poderjudicial.pr/ts/2024/2024tspr95.pdf" },
  { key: "const", cite: "U.S. Const. art. IV, § 3", parts: [["U.S. Const. art. IV, § 3. ", false]], url: "https://constitution.congress.gov/browse/article-4/section-3/" },
];
const BY = Object.fromEntries(REFS.map((r) => [r.key, r]));
// Cita parentética APA: (A; B; C) en orden alfabético de la lista de referencias
function apa(keys) {
  const ordered = REFS.filter((r) => keys.includes(r.key));
  keys.forEach((k) => { if (!BY[k]) throw new Error("Referencia desconocida: " + k); });
  return "(" + ordered.map((r) => r.cite).join("; ") + ")";
}
function fullText(r) { return r.parts.map((p) => p[0]).join("") + r.url; }
module.exports = { REFS, BY, apa, fullText };
