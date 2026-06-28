import sys
sys.stdout.reconfigure(encoding='utf-8')

from docx import Document

filepath = r'f:\1a文件\1a硕士课题\柔性取种-夹持送种小论文\lunwen .docx'

doc = Document(filepath)

print("=" * 80)
print("DOCUMENT CONTENT")
print("=" * 80)

for i, para in enumerate(doc.paragraphs):
    style = para.style.name if para.style else "None"
    text = para.text.strip()
    if text:
        print(f"\n[P{i+1}] [{style}] {text}")

# Also extract tables
print("\n\n" + "=" * 80)
print("TABLES")
print("=" * 80)

for ti, table in enumerate(doc.tables):
    print(f"\n--- Table {ti+1} ---")
    for ri, row in enumerate(table.rows):
        cells = [cell.text.strip() for cell in row.cells]
        print(f"  Row {ri+1}: {' | '.join(cells)}")
