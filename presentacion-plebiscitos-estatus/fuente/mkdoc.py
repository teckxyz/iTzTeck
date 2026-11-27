import json,re,sys
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
d=json.load(open('slides.json'))
doc=Document()
st=doc.styles['Normal']; st.font.name='Calibri'; st.font.size=Pt(12)
for s in ['Heading 1','Heading 2','Title']:
    doc.styles[s].font.name='Calibri'; doc.styles[s].font.color.rgb=RGBColor(0x0A,0x2A,0x5E)
doc.add_heading('Los plebiscitos de estatus político de Puerto Rico',0)
doc.add_paragraph('Evolución histórica desde la fundación del Estado Libre Asociado hasta la actualidad').runs[0].italic=True
doc.add_paragraph('Ficha por diapositiva y guion de la exposición oral (≈15 minutos). Para cada diapositiva se indican: número y título, contenido visible, recurso visual, notas del presentador, tiempo estimado y fuentes (APA 7).')
# resumen de tiempos
doc.add_heading('Distribución del tiempo',1)
t=doc.add_table(rows=1,cols=4); t.style='Light Grid Accent 1'
for i,h in enumerate(['N.º','Título','Tiempo','Palabras del guion']): t.rows[0].cells[i].text=h
tot=0
for s in d['slides']:
    body=re.split(r'\n\nCréditos de imágenes',s['notes'])[0]; w=len(re.sub(r'\[[^\]]*\]','',body).split()); tot+=w
    r=t.add_row().cells; r[0].text=str(s['n']); r[1].text=s['title']; r[2].text=s['time']; r[3].text=str(w)
r=t.add_row().cells; r[1].text='Total'; r[2].text='15:00'; r[3].text=str(tot)
doc.add_paragraph('Introducción: diapositivas 1–2 (2 min). Desarrollo histórico y análisis: diapositivas 3–18 (11 min). Conclusión y referencias: diapositivas 19–23 (2 min).')
# por diapositiva
doc.add_heading('Contenido por diapositiva',1)
for s in d['slides']:
    doc.add_heading(f"{s['n']}. {s['title']}",2)
    p=doc.add_paragraph(); p.add_run('Contenido visible en pantalla: ').bold=True
    for x in s['screen']: doc.add_paragraph(x, style='List Bullet')
    p=doc.add_paragraph(); p.add_run('Recurso visual: ').bold=True; p.add_run(s['visual'])
    p=doc.add_paragraph(); p.add_run('Tiempo estimado: ').bold=True; p.add_run(s['time'])
    p=doc.add_paragraph(); p.add_run('Notas del presentador:').bold=True
    for para in s['notes'].split('\n\n'): doc.add_paragraph(para)
    p=doc.add_paragraph(); p.add_run('Fuentes: ').bold=True; p.add_run(s['cites'])
# metodología
doc.add_heading('Limitaciones metodológicas de la comparación',1)
for x in [
 'Las preguntas y alternativas cambiaron en cada consulta (tres opciones en 1967 y 1993; cinco columnas en 1998; dos preguntas en 2012; opción combinada en 2017; Sí/No en 2020; tres opciones no territoriales en 2024).',
 'Los porcentajes de 1993 y 1998 se calculan sobre el total de papeletas (Álvarez Rivera); los demás, sobre votos válidos. En 2012 y 2024 se informa además el resultado incluyendo papeletas en blanco cuando es relevante.',
 'La participación de 1967 (≈66 %) procede de una compilación secundaria (Wikipedia, que cita a Nohlen, 2005). La de 2020 (≈54.7 %) es un cálculo propio con datos de la CEE (1,288,186 papeletas del plebiscito / 2,355,894 electores hábiles); el CRS estima ≈52.2 % y la CEE informa 55.69 % para la elección general.',
 'Hubo boicots (1967, 2017) y llamados al voto en blanco (2012, 2024), que afectan la comparabilidad de porcentajes y de participación.',
 'No se halló ninguna consulta de estatus posterior a 2024 (verificado al 27 de noviembre de 2026). El hecho más reciente es la Resolución Conjunta 66-2026 (16 de octubre de 2026), una petición de admisión, no un plebiscito.',
 'No se localizaron imágenes digitalizadas de dominio público de las papeletas originales de 1967, 1993 y 1998; para 1998 se muestra una recreación del formato con los resultados oficiales.']:
    doc.add_paragraph(x, style='List Bullet')
doc.add_heading('Créditos de imágenes',1)
for x in [
 'Capitolio de Puerto Rico: Brad Clinesmith (2016), CC BY-SA 2.0, Wikimedia Commons.',
 'Firma del Tratado de París (1898): litografía de Kurz & Allison, Biblioteca del Congreso, dominio público (Wikimedia Commons).',
 'Luis Muñoz Marín y Dwight D. Eisenhower, San Juan, 1960: Marion S. Trikosko, U.S. News & World Report, Biblioteca del Congreso (sin restricciones conocidas).',
 'Papeletas de 2012 y 2017: papeletas modelo de la CEE reproducidas por el Congressional Research Service (Garrett, 2024; Garrett, 2017), dominio público. Papeleta de 2020: CEE, Informe estadístico EG2020. Papeleta de 2024: CEE, papeleta modelo.',
 'Retratos (Wikimedia Commons salvo indicación): Luis A. Ferré, Gobierno de PR, 1969, DP; Carlos Romero Barceló, DP; Pedro Rosselló, Gobierno de PR, 1993, DP; Luis Fortuño, Pedro Pierluisi y Jenniffer González Colón, retratos oficiales de la Cámara de Representantes de EE. UU., DP (repositorio unitedstates/images); Ricardo Rosselló, World Travel & Tourism Council, 2019, CC BY-SA 4.0; Luis Muñoz Marín, M. S. Trikosko, 1960, DP; Roberto Sánchez Vilella, 1958, DP; Rafael Hernández Colón, Gobierno de PR, 1973, DP; Sila María Calderón, Robert D. Ward (Departamento de Defensa), 2001, DP; Aníbal Acevedo Vilá, Cámara de Representantes de EE. UU., DP; Alejandro García Padilla, retrato oficial, DP; Pedro Albizu Campos, c. 1916, DP; Fernando Martín, Robbs237, 2023, CC BY-SA 4.0; María de Lourdes Santiago y Juan Dalmau, Senado de Puerto Rico, DP.',
 'Gilberto Concepción de Gracia y Rubén Berríos Martínez: fotografías aportadas por el estudiante para uso educativo; fuente original no identificada (completar autor y origen si se conocen).']:
    doc.add_paragraph(x, style='List Bullet')
doc.add_heading('Referencias',1)
for r in d['refs']:
    p=doc.add_paragraph(); pf=p.paragraph_format; pf.left_indent=Inches(0.5); pf.first_line_indent=Inches(-0.5)
    for txt,it in r['parts']:
        run=p.add_run(txt); run.italic=bool(it)
    p.add_run(r['url'])
doc.save(sys.argv[1]); print('ok', tot)
