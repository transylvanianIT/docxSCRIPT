from docx import Document
import os


TABEL_ELEVI = "the file from where you extract text"
DECLARATIE_MODEL = "your file to being changed"
OUTPUT_DIR = "your directory"

os.makedirs(OUTPUT_DIR, exist_ok=True)


doc_elevi = Document(TABEL_ELEVI)
lista_elevi = []

for table in doc_elevi.tables:
    for r_idx, row in enumerate(table.rows):
        cells = [cell.text.strip() for cell in row.cells]


        if r_idx == 0:
            continue

        if len(cells) > 1:
            nume_complet = cells[1]  
            if nume_complet:
                parts = nume_complet.split()
                if len(parts) > 1:
                    parts[1] = parts[1].upper()  
                lista_elevi.append(" ".join(parts))

print(f"Am găsit {len(lista_elevi)} elevi în tabel.")


def replace_text(doc, old, new):
    for p in doc.paragraphs:
        if old in p.text:
            for run in p.runs:
                if old in run.text:
                    run.text = run.text.replace(old, new)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                replace_text(cell, old, new)


NUME_MODEL = "where u want it"


for elev in lista_elevi:
    doc = Document(DECLARATIE_MODEL)
    replace_text(doc, NUME_MODEL, elev)
    output_path = os.path.join(OUTPUT_DIR, f"Declaratie_{elev.replace(' ', '_')}.docx")
    doc.save(output_path)

print(f"Declaratiile au fost generate in folderul: {OUTPUT_DIR}")
