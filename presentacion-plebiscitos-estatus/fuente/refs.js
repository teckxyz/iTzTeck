// Referencias en APA 7.ª edición, en orden alfabético.
// parts: [texto, cursiva]; cite: forma de la cita parentética.
const R = (key, cite, parts, url) => ({ key, cite, parts, url });
const REFS = [
  R("alv93", "Álvarez Rivera, s.f.-a", [["Álvarez Rivera, M. (s.f.-a). ", 0], ["1993 status plebiscite vote summary", 1], [". Elections in Puerto Rico. ", 0]], "https://www.electionspuertorico.org/1993/summary.html"),
  R("alv98", "Álvarez Rivera, s.f.-b", [["Álvarez Rivera, M. (s.f.-b). ", 0], ["1998 status plebiscite vote summary", 1], [". Elections in Puerto Rico. ", 0]], "https://www.electionspuertorico.org/1998/summary.html"),
  R("alv67def", "Álvarez Rivera, s.f.-c", [["Álvarez Rivera, M. (s.f.-c). ", 0], ["Definición de las fórmulas del plebiscito de status del 23 de julio de 1967", 1], [". Elecciones en Puerto Rico. ", 0]], "https://www.electionspuertorico.org/referencia/plebiscito67.html"),
  R("alv67", "Álvarez Rivera, s.f.-d", [["Álvarez Rivera, M. (s.f.-d). ", 0], ["Escrutinio del plebiscito del 23 de julio de 1967", 1], [". Elecciones en Puerto Rico. ", 0]], "https://www.electionspuertorico.org/archivo/1967.html"),
  R("alv17", "Álvarez Rivera, s.f.-e", [["Álvarez Rivera, M. (s.f.-e). ", 0], ["June 11, 2017 plebiscite: Canvass by municipalities", 1], [". Elections in Puerto Rico. ", 0]], "https://www.electionspuertorico.org/2017/municipalities.php"),
  R("alv12", "Álvarez Rivera, s.f.-f", [["Álvarez Rivera, M. (s.f.-f). ", 0], ["November 6, 2012 political status plebiscite canvass: Islandwide totals", 1], [". Elections in Puerto Rico. ", 0]], "https://electionspuertorico.org/2012/plebiscite.vote.php"),
  R("arana", "Arana-Soto, 1968", [["Arana-Soto, S. (1968). La política exterior de Puerto Rico. ", 0], ["Revista de Política Internacional", 1], [", (97), 79–144. ", 0]], "https://www.cepc.gob.es/sites/default/files/2021-12/33773rpi097079.pdf"),
  R("cee20", "CEE, s.f.", [["Comisión Estatal de Elecciones de Puerto Rico. (s.f.). ", 0], ["Informe estadístico: Elecciones generales, 3 de noviembre de 2020", 1], [". ", 0]], "https://ww2.ceepur.org/sites/ComisionEE/es-pr/Documents/Informe-estadistico-EG2020.pdf"),
  R("cee24g", "CEE, 2024a", [["Comisión Estatal de Elecciones de Puerto Rico. (2024a). ", 0], ["Elecciones Generales 2024: Escrutinio general, gobernador", 1], [". ", 0]], "https://elecciones2024.ceepur.org/Escrutinio_General_121/index.html"),
  R("cee24b", "CEE, 2024b", [["Comisión Estatal de Elecciones de Puerto Rico. (2024b). ", 0], ["Papeleta modelo: Plebiscito sobre las alternativas de estatus de la Puerto Rico Status Act, HR 8393", 1], [". ", 0]], "https://ceepur.org/plebiscito2024/docs/Modelo_001ple_SAN%20JUAN_17.pdf"),
  R("cee25", "CEE, 2025", [["Comisión Estatal de Elecciones de Puerto Rico. (2025). ", 0], ["Plebiscito 2024: Resultados isla", 1], [" [Escrutinio general certificado el 17 de enero de 2025]. ", 0]], "https://elecciones2024.ceepur.org/Plebiscito_2024_122/index.html"),
  R("crs13", "Congressional Research Service, 2013", [["Congressional Research Service. (2013). ", 0], ["Puerto Rico's political status and the 2012 plebiscite: Background and key questions", 1], [" (CRS Report No. R42765). ", 0]], "https://www.everycrsreport.com/reports/R42765.html"),
  R("downes", "Downes v. Bidwell, 1901", [["Downes v. Bidwell", 1], [", 182 U.S. 244 (1901). ", 0]], "https://www.law.cornell.edu/supremecourt/text/182/244"),
  R("ep_gob", "Enciclopedia de Puerto Rico, s.f.-a", [["Enciclopedia de Puerto Rico. (s.f.-a). ", 0], ["Cronología de gobernadores puertorriqueños", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/cronologia-de-gobernadores-puertorriquenos/"),
  R("ep_vieques", "Enciclopedia de Puerto Rico, s.f.-b", [["Enciclopedia de Puerto Rico. (s.f.-b). ", 0], ["Fin de la Marina de Estados Unidos en Vieques", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/fin-de-la-marina-de-estados-unidos-en-vieques/"),
  R("ep_gcg", "Enciclopedia de Puerto Rico, s.f.-c", [["Enciclopedia de Puerto Rico. (s.f.-c). ", 0], ["Gilberto Concepción de Gracia", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/gilberto-concepcion-de-gracia/"),
  R("ep_1950", "Enciclopedia de Puerto Rico, s.f.-d", [["Enciclopedia de Puerto Rico. (s.f.-d). ", 0], ["Insurrección nacionalista de 1950", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/insurreccion-nacionalista-1950/"),
  R("ep_ferre", "Enciclopedia de Puerto Rico, s.f.-e", [["Enciclopedia de Puerto Rico. (s.f.-e). ", 0], ["Luis A. Ferré Aguayo", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/luis-a-ferre-aguayo/"),
  R("ep_munoz", "Enciclopedia de Puerto Rico, s.f.-f", [["Enciclopedia de Puerto Rico. (s.f.-f). ", 0], ["Luis Muñoz Marín", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/luis-munoz-marin/"),
  R("ep_rhc", "Enciclopedia de Puerto Rico, s.f.-g", [["Enciclopedia de Puerto Rico. (s.f.-g). ", 0], ["Rafael Hernández Colón", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/rafael-hernandez-colon/"),
  R("ep_paris", "Enciclopedia de Puerto Rico, s.f.-h", [["Enciclopedia de Puerto Rico. (s.f.-h). ", 0], ["Tratado de París", 1], [". Fundación Puertorriqueña de las Humanidades. ", 0]], "https://enciclopediapr.org/content/tratado-de-paris/"),
  R("garrett17", "Garrett, 2017", [["Garrett, R. S. (2017). ", 0], ["Political status of Puerto Rico: Brief background and recent developments for Congress", 1], [" (CRS Report No. R44721, versión del 12 de junio). Congressional Research Service. ", 0]], "https://www.everycrsreport.com/files/20170612_R44721_75f22b189dd9a74a02c61edb05e79d1a8fb85407.pdf"),
  R("garrett24", "Garrett, 2024", [["Garrett, R. S. (2024). ", 0], ["Political status of Puerto Rico: Brief background and recent developments for Congress", 1], [" (CRS Report No. R44721). Congressional Research Service. ", 0]], "https://www.everycrsreport.com/reports/R44721.html"),
  R("ley51", "Ley Núm. 51, 2020", [["Ley para la Definición Final del Estatus Político de Puerto Rico, Ley Núm. 51 de 2020 (P.R.). ", 0]], "https://bvirtualogp.pr.gov/ogp/Bvirtual/leyesreferencia/PDF/51-2020.pdf"),
  R("ley165", "Ley Núm. 165, 2020", [["Ley para Implementar la Petición de Estadidad del Plebiscito de 2020, Ley Núm. 165 de 2020 (P.R.). ", 0]], "https://bvirtualogp.pr.gov/ogp/Bvirtual/leyesreferencia/PDF/165-2020.pdf"),
  R("metro24", "Metro Puerto Rico, 2024", [["Metro Puerto Rico. (2024, 4 de julio). Jenniffer González sobre voto en blanco en el plebiscito: “Si quieren perder el voto, voto perdido”. ", 0]], "https://www.metro.pr/noticias/2024/07/04/jenniffer-gonzalez-sobre-voto-en-blanco-en-el-plebiscito-si-quieren-perder-el-voto-voto-perdido/"),
  R("metro26", "Metro Puerto Rico, 2026", [["Metro Puerto Rico. (2026, 16 de octubre). Gobernadora firma solicitud de admisión de Puerto Rico como estado. ", 0]], "https://www.metro.pr/noticias/2026/10/16/gobernadora-firma-solicitud-de-admision-de-puerto-rico-como-estado/"),
  R("nga_acevedo", "National Governors Association, s.f.-a", [["National Governors Association. (s.f.-a). ", 0], ["Anibal Acevedo Vilá", 1], [". ", 0]], "https://www.nga.org/governor/anibal-acevedo-vila/"),
  R("nga_sv", "National Governors Association, s.f.-b", [["National Governors Association. (s.f.-b). ", 0], ["Roberto Sanchez-Vilella", 1], [". ", 0]], "https://www.nga.org/governor/roberto-sanchez-vilella/"),
  R("ph17", "Primera Hora, 2017", [["Primera Hora. (2017). Gobernador convierte en ley el “Plan Tennessee”. ", 0]], "https://www.primerahora.com/noticias/gobierno-politica/notas/gobernador-convierte-en-ley-el-plan-tennessee/"),
  R("sanchezvalle", "Puerto Rico v. Sánchez Valle, 2016", [["Puerto Rico v. Sánchez Valle", 1], [", 579 U.S. 59 (2016). ", 0]], "https://www.law.cornell.edu/supremecourt/text/15-108"),
  R("promesa", "PROMESA, 2016", [["Puerto Rico Oversight, Management, and Economic Stability Act [PROMESA], Pub. L. No. 114-187, 130 Stat. 549 (2016). ", 0]], "https://www.govinfo.gov/app/details/PLAW-114publ187"),
  R("prr20", "Puerto Rico Report, 2020", [["Puerto Rico Report. (2020, 27 de septiembre). DOJ and Governor Vazquez correspond on plebiscite. ", 0]], "https://puertoricoreport.com/doj-and-governor-vazquez-correspond-on-plebiscite/"),
  R("tspr24", "Tribunal Supremo de Puerto Rico, 2024", [["Tribunal Supremo de Puerto Rico. (2024). ", 0], ["2024 TSPR 95", 1], [". ", 0]], "https://dts.poderjudicial.pr/ts/2024/2024tspr95.pdf"),
  R("truman", "Truman, 1952", [["Truman, H. S. (1952, 22 de abril). ", 0], ["Special message to the Congress transmitting the Constitution of the Commonwealth of Puerto Rico", 1], [". The American Presidency Project. ", 0]], "https://www.presidency.ucsb.edu/documents/special-message-the-congress-transmitting-the-constitution-the-commonwealth-puerto-rico"),
  R("const", "U.S. Const. art. IV, § 3", [["U.S. Const. art. IV, § 3. ", 0]], "https://constitution.congress.gov/browse/article-4/section-3/"),
  R("wapa13", "WAPA.tv, 2013", [["WAPA.tv. (2013, 22 de noviembre). ALAS reclama representación del ELA soberano. ", 0]], "https://www.wapa.tv/noticias/politica/alas-reclama-representacion-del-ela-soberano_20131122397500.html"),
  R("wk67", "“1967 Puerto Rican status referendum”, 2026", [["1967 Puerto Rican status referendum. (2026). En ", 0], ["Wikipedia", 1], [". ", 0]], "https://en.wikipedia.org/wiki/1967_Puerto_Rican_status_referendum"),
  R("wk_martin", "“Fernando Martín García”, 2026", [["Fernando Martín García. (2026). En ", 0], ["Wikipedia", 1], [". ", 0]], "https://en.wikipedia.org/wiki/Fernando_Mart%C3%ADn_Garc%C3%ADa"),
  R("wk_mls", "“María de Lourdes Santiago”, 2026", [["María de Lourdes Santiago. (2026). En ", 0], ["Wikipedia", 1], [". ", 0]], "https://en.wikipedia.org/wiki/Mar%C3%ADa_de_Lourdes_Santiago"),
  R("wk_mus", "“Movimiento Unión Soberanista”, 2026", [["Movimiento Unión Soberanista. (2026). En ", 0], ["Wikipedia", 1], [". ", 0]], "https://en.wikipedia.org/wiki/Movimiento_Uni%C3%B3n_Soberanista"),
  R("wk_sob", "“Sovereigntism (Puerto Rico)”, 2026", [["Sovereigntism (Puerto Rico). (2026). En ", 0], ["Wikipedia", 1], [". ", 0]], "https://en.wikipedia.org/wiki/Sovereigntism_(Puerto_Rico)"),
];
const norm = (r) => r.parts.map((p) => p[0]).join("").replace("(s.f.", "(0000").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
REFS.sort((a, b) => (norm(a) < norm(b) ? -1 : norm(a) > norm(b) ? 1 : 0));
const BY = Object.fromEntries(REFS.map((r) => [r.key, r]));
let ceeDefined = false;
function apa(keys) {
  keys.forEach((k) => { if (!BY[k]) throw new Error("Referencia desconocida: " + k); });
  const groups = [];
  REFS.filter((r) => keys.includes(r.key)).forEach((r) => {
    const i = r.cite.lastIndexOf(", "); const au = r.cite.slice(0, i), yr = r.cite.slice(i + 2);
    const g = groups.find((x) => x.au === au);
    if (g) g.yrs.push(yr); else groups.push({ au, yrs: [yr] });
  });
  return "(" + groups.map((g) => {
    let au = g.au;
    if (au === "CEE" && !ceeDefined) { au = "Comisión Estatal de Elecciones de Puerto Rico [CEE]"; ceeDefined = true; }
    return au + ", " + g.yrs.join(", ");
  }).join("; ") + ")";
}
function full(r) { return r.parts.map((p) => p[0]).join("") + r.url; }
module.exports = { REFS, BY, apa, full };
