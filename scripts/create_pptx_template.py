from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import os

# Configuration
TEMPLATE_PNG = 'templates/certificate_template.png'
OUTPUT_PPTX = 'templates/certificate_template.pptx'

def create_template():
    if not os.path.exists(TEMPLATE_PNG):
        print(f"Error: {TEMPLATE_PNG} not found.")
        return

    # Create presentation
    prs = Presentation()
    
    # Set slide size to A4 Landscape (11.69 x 8.27 inches)
    prs.slide_width = Inches(11.69)
    prs.slide_height = Inches(8.27)

    # Add a blank slide
    blank_slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_slide_layout)

    # Add background image
    slide.shapes.add_picture(TEMPLATE_PNG, 0, 0, width=prs.slide_width, height=prs.slide_height)

    # Add placeholder text box for <<name>>
    left = Inches(0)
    top = prs.slide_height / 2 - Inches(0.5)
    width = prs.slide_width
    height = Inches(1)
    
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.text = "<<name>>"
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Format text
    run = tf.paragraphs[0].runs[0]
    run.font.name = 'Arial'
    run.font.size = Pt(44)
    run.font.bold = True
    run.font.color.rgb = RGBColor(25, 25, 112) # Dark Midnight Blue

    # Save PPTX
    prs.save(OUTPUT_PPTX)
    print(f"Created PPTX template: {OUTPUT_PPTX}")

if __name__ == "__main__":
    create_template()
