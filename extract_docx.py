from docx import Document

doc = Document('/vercel/sandbox/uploads/lab 1.docx')
for para in doc.paragraphs:
    print(para.text)

# Also extract tables if any
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            if cell.text.strip():
                print(cell.text)
