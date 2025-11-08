from docx import Document

doc = Document('/vercel/sandbox/uploads/GUIA-PROYECTO DE INVESTIGACION-3RO BGU ABCD-25-26-EA.docx')

print("=" * 80)
print("CONTENIDO DEL DOCUMENTO")
print("=" * 80)

for para in doc.paragraphs:
    if para.text.strip():
        print(para.text)

print("\n" + "=" * 80)
print("TABLAS EN EL DOCUMENTO")
print("=" * 80)

for i, table in enumerate(doc.tables):
    print(f"\n--- Tabla {i+1} ---")
    for row in table.rows:
        row_text = [cell.text.strip() for cell in row.cells]
        print(" | ".join(row_text))
