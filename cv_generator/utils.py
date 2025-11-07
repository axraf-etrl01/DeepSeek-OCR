"""
Utility functions for document generation
"""
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def set_font(run, font_name, font_size, bold=False, color=None):
    """Set font properties for a run"""
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_heading_custom(doc, text, level=1, font_name="Times New Roman"):
    """Add a custom formatted heading"""
    heading = doc.add_heading(level=level)
    run = heading.add_run(text)
    
    if level == 1:
        run.font.size = Pt(16)
        run.font.bold = True
        run.font.color.rgb = RGBColor(44, 62, 80)  # Dark blue-gray
    elif level == 2:
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = RGBColor(52, 73, 94)
    else:
        run.font.size = Pt(12)
        run.font.bold = True
    
    run.font.name = font_name
    heading.paragraph_format.space_after = Pt(6)
    heading.paragraph_format.space_before = Pt(12)
    
    return heading


def add_paragraph_with_format(doc, text, font_name="Times New Roman", 
                               font_size=12, line_spacing=1.5, 
                               alignment=WD_ALIGN_PARAGRAPH.LEFT):
    """Add a formatted paragraph"""
    para = doc.add_paragraph()
    run = para.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(font_size)
    
    para.paragraph_format.line_spacing = line_spacing
    para.paragraph_format.alignment = alignment
    para.paragraph_format.space_after = Pt(6)
    
    return para


def create_element(name):
    """Create an XML element"""
    return OxmlElement(name)


def create_attribute(element, name, value):
    """Create an attribute for an XML element"""
    element.set(qn(name), value)


def add_page_number(paragraph):
    """Add page number field to a paragraph"""
    run = paragraph.add_run()
    
    # Create page number field
    fldChar1 = create_element('w:fldChar')
    create_attribute(fldChar1, 'w:fldCharType', 'begin')
    
    instrText = create_element('w:instrText')
    create_attribute(instrText, 'xml:space', 'preserve')
    instrText.text = 'PAGE'
    
    fldChar2 = create_element('w:fldChar')
    create_attribute(fldChar2, 'w:fldCharType', 'end')
    
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    
    return run


def add_total_pages(paragraph):
    """Add total pages field to a paragraph"""
    run = paragraph.add_run()
    
    # Create total pages field
    fldChar1 = create_element('w:fldChar')
    create_attribute(fldChar1, 'w:fldCharType', 'begin')
    
    instrText = create_element('w:instrText')
    create_attribute(instrText, 'xml:space', 'preserve')
    instrText.text = 'NUMPAGES'
    
    fldChar2 = create_element('w:fldChar')
    create_attribute(fldChar2, 'w:fldCharType', 'end')
    
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    
    return run


def set_cell_background(cell, color):
    """Set background color for a table cell"""
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), color)
    cell._element.get_or_add_tcPr().append(shading_elm)


def set_cell_border(cell, **kwargs):
    """Set borders for a table cell"""
    tc = cell._element
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    
    for edge in ('top', 'left', 'bottom', 'right'):
        if edge in kwargs:
            edge_element = OxmlElement(f'w:{edge}')
            edge_element.set(qn('w:val'), 'single')
            edge_element.set(qn('w:sz'), '4')
            edge_element.set(qn('w:color'), kwargs[edge])
            tcBorders.append(edge_element)
    
    tcPr.append(tcBorders)
