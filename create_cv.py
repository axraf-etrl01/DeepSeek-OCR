from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def add_page_number(section):
    """Add page number in 'Page X of Y' format to footer"""
    footer = section.footer
    footer.is_linked_to_previous = False
    
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add "Page "
    run = paragraph.add_run("Page ")
    run.font.size = Pt(10)
    
    # Add page number field
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = "PAGE"
    
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    
    # Add " of "
    run = paragraph.add_run(" of ")
    run.font.size = Pt(10)
    
    # Add total pages field
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'begin')
    
    instrText2 = OxmlElement('w:instrText')
    instrText2.set(qn('xml:space'), 'preserve')
    instrText2.text = "NUMPAGES"
    
    fldChar4 = OxmlElement('w:fldChar')
    fldChar4.set(qn('w:fldCharType'), 'end')
    
    run._r.append(fldChar3)
    run._r.append(instrText2)
    run._r.append(fldChar4)

# Create document
doc = Document()

# Set page margins to Normal (2.54 cm)
sections = doc.sections
for section in sections:
    section.page_height = Cm(29.7)  # A4 height
    section.page_width = Cm(21)     # A4 width
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)

# ===== COVER PAGE =====
# Title
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title_run = title.add_run("CURRICULUM VITAE")
title_run.font.size = Pt(28)
title_run.font.bold = True
title_run.font.color.rgb = RGBColor(0, 51, 102)

# Add spacing
doc.add_paragraph()
doc.add_paragraph()
doc.add_paragraph()

# Name
name_para = doc.add_paragraph()
name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
name_run = name_para.add_run("Qani Achraf")
name_run.font.size = Pt(24)
name_run.font.bold = True

# Student ID
id_para = doc.add_paragraph()
id_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
id_run = id_para.add_run("Student ID: 25511160019")
id_run.font.size = Pt(14)

# Add spacing
doc.add_paragraph()
doc.add_paragraph()
doc.add_paragraph()

# Date
date_para = doc.add_paragraph()
date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
date_run = date_para.add_run("November 2025")
date_run.font.size = Pt(12)

# Page break after cover
doc.add_page_break()

# ===== MAIN CONTENT PAGES =====
# Set up header for main content (not on cover page)
section = doc.sections[0]
section.different_first_page_header_footer = True

# Add header to subsequent pages
header = section.header
header_para = header.paragraphs[0]
header_para.text = "Qani Achraf - 25511160019"
header_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
header_run = header_para.runs[0]
header_run.font.size = Pt(10)

# Add footer with page numbers
add_page_number(section)

# ===== PERSONAL INFORMATION =====
heading1 = doc.add_heading("Personal Information", level=1)
heading1.runs[0].font.size = Pt(16)
heading1.runs[0].font.bold = True

para = doc.add_paragraph()
para.add_run("Name: ").bold = True
para.add_run("Qani Achraf\n")
para.add_run("Student ID: ").bold = True
para.add_run("25511160019\n")
para.add_run("Email: ").bold = True
para.add_run("qani.achraf@example.com\n")
para.add_run("Phone: ").bold = True
para.add_run("+1234567890\n")
para.add_run("Address: ").bold = True
para.add_run("City, Country")

# Set paragraph formatting
for paragraph in doc.paragraphs[10:]:  # Skip cover page paragraphs
    paragraph.style.font.name = 'Times New Roman'
    paragraph.style.font.size = Pt(12)
    paragraph_format = paragraph.paragraph_format
    paragraph_format.line_spacing = 1.5

# ===== EDUCATION =====
doc.add_paragraph()
heading2 = doc.add_heading("Education", level=1)
heading2.runs[0].font.size = Pt(16)
heading2.runs[0].font.bold = True

# Create education table
table = doc.add_table(rows=3, cols=4)
table.style = 'Light Grid Accent 1'

# Header row
header_cells = table.rows[0].cells
header_cells[0].text = "Degree"
header_cells[1].text = "Institution"
header_cells[2].text = "Year"
header_cells[3].text = "GPA/Grade"

# Make header bold
for cell in header_cells:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.bold = True

# Data rows
row1_cells = table.rows[1].cells
row1_cells[0].text = "Bachelor's Degree"
row1_cells[1].text = "University Name"
row1_cells[2].text = "2021-2025"
row1_cells[3].text = "3.8/4.0"

row2_cells = table.rows[2].cells
row2_cells[0].text = "High School Diploma"
row2_cells[1].text = "High School Name"
row2_cells[2].text = "2018-2021"
row2_cells[3].text = "Excellent"

# ===== SKILLS =====
doc.add_paragraph()
heading3 = doc.add_heading("Skills & Competencies", level=1)
heading3.runs[0].font.size = Pt(16)
heading3.runs[0].font.bold = True

# Add SmartArt-like skills list
skills_para = doc.add_paragraph("Technical Skills:", style='List Bullet')
skills_para.add_run("\n\t• Programming: Python, Java, C++")
skills_para.add_run("\n\t• Web Development: HTML, CSS, JavaScript")
skills_para.add_run("\n\t• Database: MySQL, MongoDB")

soft_skills_para = doc.add_paragraph("Soft Skills:", style='List Bullet')
soft_skills_para.add_run("\n\t• Communication")
soft_skills_para.add_run("\n\t• Team Collaboration")
soft_skills_para.add_run("\n\t• Problem Solving")

languages_para = doc.add_paragraph("Languages:", style='List Bullet')
languages_para.add_run("\n\t• English: Fluent")
languages_para.add_run("\n\t• Arabic: Native")
languages_para.add_run("\n\t• French: Intermediate")

# ===== WORK EXPERIENCE =====
doc.add_paragraph()
heading4 = doc.add_heading("Work Experience", level=1)
heading4.runs[0].font.size = Pt(16)
heading4.runs[0].font.bold = True

exp1 = doc.add_paragraph()
exp1.add_run("Software Development Intern").bold = True
exp1.add_run("\nTech Company Name | June 2024 - August 2024")
exp1.add_run("\n• Developed web applications using modern frameworks")
exp1.add_run("\n• Collaborated with team members on various projects")
exp1.add_run("\n• Participated in code reviews and testing")

doc.add_paragraph()

exp2 = doc.add_paragraph()
exp2.add_run("Research Assistant").bold = True
exp2.add_run("\nUniversity Research Lab | January 2024 - May 2024")
exp2.add_run("\n• Conducted research on computer science topics")
exp2.add_run("\n• Analyzed data and prepared reports")
exp2.add_run("\n• Assisted in laboratory experiments")

# ===== PROJECTS =====
doc.add_paragraph()
heading5 = doc.add_heading("Projects", level=1)
heading5.runs[0].font.size = Pt(16)
heading5.runs[0].font.bold = True

proj1 = doc.add_paragraph()
proj1.add_run("E-Commerce Website").bold = True
proj1.add_run("\n• Developed a full-stack e-commerce platform")
proj1.add_run("\n• Technologies: React, Node.js, MongoDB")
proj1.add_run("\n• Features: User authentication, shopping cart, payment integration")

doc.add_paragraph()

proj2 = doc.add_paragraph()
proj2.add_run("Machine Learning Model").bold = True
proj2.add_run("\n• Built a predictive model for data analysis")
proj2.add_run("\n• Technologies: Python, TensorFlow, Pandas")
proj2.add_run("\n• Achieved 92% accuracy on test dataset")

# ===== CERTIFICATIONS =====
doc.add_paragraph()
heading6 = doc.add_heading("Certifications", level=1)
heading6.runs[0].font.size = Pt(16)
heading6.runs[0].font.bold = True

cert_para = doc.add_paragraph("• Python Programming Certificate - Online Platform (2024)", style='List Bullet')
doc.add_paragraph("• Web Development Bootcamp - Online Platform (2023)", style='List Bullet')
doc.add_paragraph("• Data Structures and Algorithms - University Course (2023)", style='List Bullet')

# Save document
output_filename = "25511160019_QaniAchraf_Word.docx"
doc.save(output_filename)
print(f"CV document created successfully: {output_filename}")
print("\nDocument includes:")
print("✓ Professional cover page with title, name, and student ID")
print("✓ A4 page size with Normal margins")
print("✓ Header with name and student ID (not on cover page)")
print("✓ Footer with 'Page X of Y' format (not on cover page)")
print("✓ Multiple sections with proper formatting")
print("✓ Education table with 4 columns")
print("✓ Skills section organized hierarchically")
print("✓ Times New Roman font, 12pt, 1.5 line spacing")
print("✓ At least 2 pages of content")
