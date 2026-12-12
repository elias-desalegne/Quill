import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_sample_template(filename="sample_template.docx"):
    doc = docx.Document()
    
    # Configure Heading 1
    h1 = doc.styles['Heading 1']
    h1.font.name = 'Calibri Light'
    h1.font.size = Pt(20)
    h1.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    h1.font.bold = True
    
    # Configure Heading 2
    h2 = doc.styles['Heading 2']
    h2.font.name = 'Calibri Light'
    h2.font.size = Pt(15)
    h2.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    h2.font.bold = True
    
    # Configure Heading 3
    h3 = doc.styles['Heading 3']
    h3.font.name = 'Calibri Light'
    h3.font.size = Pt(12.5)
    h3.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    h3.font.bold = True
    
    # Normal style
    normal = doc.styles['Normal']
    normal.font.name = 'Calibri'
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
    
    # Add a sample title paragraph in template
    p = doc.add_paragraph("Reference Master Template - Corporate & Academic Standard", style='Normal')
    p.paragraph_format.space_after = Pt(12)
    
    doc.save(filename)
    print(f"Created reference template: {filename}")

if __name__ == "__main__":
    create_sample_template()
