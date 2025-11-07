from docx import Document

doc = Document('/vercel/sandbox/uploads/lab 1.docx')

print("=" * 80)
print("DOCUMENT CONTENT:")
print("=" * 80)

for i, para in enumerate(doc.paragraphs):
    if para.text.strip():
        print(f"Para {i}: {para.text}")

print("\n" + "=" * 80)
print("TABLES:")
print("=" * 80)

for table_idx, table in enumerate(doc.tables):
    print(f"\nTable {table_idx}:")
    for row_idx, row in enumerate(table.rows):
        row_data = [cell.text for cell in row.cells]
        print(f"  Row {row_idx}: {row_data}")
