"""
Professional CV Generator
Generates a Word document following lab requirements
"""
import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from config import *
from utils import *


class CVGenerator:
    def __init__(self):
        self.doc = Document()
        self.setup_document()
    
    def setup_document(self):
        """Setup document with A4 size and normal margins"""
        section = self.doc.sections[0]
        
        # Set A4 page size (210mm x 297mm)
        section.page_height = Inches(11.69)
        section.page_width = Inches(8.27)
        
        # Set normal margins (1 inch = 2.54 cm)
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
    
    def add_cover_page(self):
        """Create a professional cover page"""
        # Title
        title = self.doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title.add_run(DOC_SETTINGS['cover_title'])
        title_run.font.name = DOC_SETTINGS['font_name_english']
        title_run.font.size = Pt(28)
        title_run.font.bold = True
        title_run.font.color.rgb = RGBColor(31, 78, 121)
        
        # Add spacing
        for _ in range(3):
            self.doc.add_paragraph()
        
        # Subtitle
        subtitle = self.doc.add_paragraph()
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        subtitle_run = subtitle.add_run(DOC_SETTINGS['cover_subtitle'])
        subtitle_run.font.name = DOC_SETTINGS['font_name_english']
        subtitle_run.font.size = Pt(18)
        subtitle_run.font.color.rgb = RGBColor(68, 114, 196)
        
        # Add spacing
        for _ in range(4):
            self.doc.add_paragraph()
        
        # Author information
        author = self.doc.add_paragraph()
        author.alignment = WD_ALIGN_PARAGRAPH.CENTER
        author_run = author.add_run(f"{PERSONAL_INFO['name']}\n")
        author_run.font.name = DOC_SETTINGS['font_name_english']
        author_run.font.size = Pt(16)
        author_run.font.bold = True
        
        student_id_run = author.add_run(f"Student ID: {PERSONAL_INFO['student_id']}")
        student_id_run.font.name = DOC_SETTINGS['font_name_english']
        student_id_run.font.size = Pt(14)
        
        # Add spacing
        for _ in range(6):
            self.doc.add_paragraph()
        
        # Date
        date = self.doc.add_paragraph()
        date.alignment = WD_ALIGN_PARAGRAPH.CENTER
        date_run = date.add_run("November 2025")
        date_run.font.name = DOC_SETTINGS['font_name_english']
        date_run.font.size = Pt(12)
        
        # Page break after cover
        self.doc.add_page_break()
    
    def add_personal_info_section(self):
        """Add personal information section with photo"""
        # Add heading
        add_heading_custom(self.doc, "Personal Information", level=1)
        
        # Create a table for layout (1 row, 2 columns)
        table = self.doc.add_table(rows=1, cols=2)
        table.autofit = False
        table.allow_autofit = False
        
        # Left column - text information
        left_cell = table.rows[0].cells[0]
        left_cell.width = Inches(4)
        
        # Add personal details
        info_text = f"""Name: {PERSONAL_INFO['name']}
Student ID: {PERSONAL_INFO['student_id']}
Email: {PERSONAL_INFO['email']}
Phone: {PERSONAL_INFO['phone']}
Address: {PERSONAL_INFO['address']}
LinkedIn: {PERSONAL_INFO['linkedin']}
GitHub: {PERSONAL_INFO['github']}"""
        
        para = left_cell.paragraphs[0]
        run = para.add_run(info_text)
        run.font.name = DOC_SETTINGS['font_name_english']
        run.font.size = Pt(11)
        para.paragraph_format.line_spacing = 1.3
        
        # Right column - photo
        right_cell = table.rows[0].cells[1]
        right_cell.width = Inches(2)
        
        # Add photo if exists
        photo_path = '/vercel/sandbox/cv_generator/assets/profile_photo.png'
        if os.path.exists(photo_path):
            para = right_cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = para.add_run()
            run.add_picture(photo_path, width=Inches(1.57))  # 4cm width
        
        self.doc.add_paragraph()  # Spacing
    
    def add_summary_section(self):
        """Add professional summary"""
        add_heading_custom(self.doc, "Professional Summary", level=1)
        add_paragraph_with_format(
            self.doc, 
            SUMMARY.strip(),
            font_name=DOC_SETTINGS['font_name_english'],
            font_size=DOC_SETTINGS['font_size'],
            line_spacing=DOC_SETTINGS['line_spacing']
        )
        self.doc.add_paragraph()  # Spacing