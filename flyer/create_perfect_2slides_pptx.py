import os
import fitz # PyMuPDF
from pptx import Presentation
from pptx.util import Inches

def mm_to_inches(mm):
    return Inches(mm / 25.4)

def main():
    slide1_png_path = "/Users/mickey/dev/Business Develop/flyer/flyer_perfect_300dpi.png"
    slide2_png_path = "/Users/mickey/dev/Business Develop/flyer/flyer_large_300dpi.png"
    output_path = "/Users/mickey/Downloads/店舗専用AIシステムアラカルト_A4チラシ.pptx"

    # Create Presentation with 2 Slides
    prs = Presentation()
    prs.slide_width = mm_to_inches(210)  # A4 210mm
    prs.slide_height = mm_to_inches(297) # A4 297mm
    blank_layout = prs.slide_layouts[6]

    # ==================== SLIDE 1: Original Size (100% Visual Match) ====================
    slide1 = prs.slides.add_slide(blank_layout)
    slide1.shapes.add_picture(slide1_png_path, 0, 0, mm_to_inches(210), mm_to_inches(297))

    # ==================== SLIDE 2: Large Font Version (100% Visual Match) ====================
    slide2 = prs.slides.add_slide(blank_layout)
    slide2.shapes.add_picture(slide2_png_path, 0, 0, mm_to_inches(210), mm_to_inches(297))

    # Save Presentation (Safely via python-pptx without touching active PowerPoint application)
    prs.save(output_path)
    print(f"Perfect 2-Slide PPTX Presentation saved successfully to {output_path}!")

if __name__ == "__main__":
    main()
