from docx import Document
import os

path = 'c:/Users/corpa/OneDrive/Escritorio/Agente IA OP/data/Plantilla_OP_Maestra.docx'
doc = Document(path)

print("--- TEXTO ENCONTRADO EN EL WORD EJEMPLO ---")
for i, p in enumerate(doc.paragraphs):
    if p.text.strip():
        print(f"P{i}: {p.text}")

print("\n--- TABLAS ENCONTRADAS ---")
for t in doc.tables:
    for r in t.rows:
        row_text = [c.text.strip() for c in r.cells]
        print(f"Row: {row_text}")
