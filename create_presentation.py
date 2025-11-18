#!/usr/bin/env python3
"""
Script to create a PowerPoint presentation about Future Computers
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def create_future_computers_presentation():
    # Create presentation object
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Title Slide
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Add title
    title_box = slide1.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1))
    title_frame = title_box.text_frame
    title_frame.text = "Future Computers"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(60)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 102, 204)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Add subtitle
    subtitle_box = slide1.shapes.add_textbox(Inches(1), Inches(4), Inches(8), Inches(0.8))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Exploring Tomorrow's Computing Technology"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.color.rgb = RGBColor(100, 100, 100)
    subtitle_para.alignment = PP_ALIGN.CENTER
    
    # Add background color
    background = slide1.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)
    
    # Slide 2: Quantum Computing
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide2.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # Title
    title_box = slide2.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Quantum Computing"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 102, 204)
    
    # Content
    content_box = slide2.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    points = [
        "Harnesses quantum mechanics for unprecedented processing power",
        "Solves complex problems in seconds that would take classical computers millennia",
        "Applications in cryptography, drug discovery, and climate modeling",
        "Major tech companies investing billions in quantum research",
        "Expected to revolutionize AI and machine learning capabilities"
    ]
    
    for point in points:
        p = content_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(22)
        p.level = 0
        p.space_before = Pt(12)
        p.font.color.rgb = RGBColor(50, 50, 50)
    
    # Slide 3: Neuromorphic Computing
    slide3 = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide3.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # Title
    title_box = slide3.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Neuromorphic Computing"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 102, 204)
    
    # Content
    content_box = slide3.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    points = [
        "Brain-inspired computing architecture mimicking neural networks",
        "Extremely energy-efficient compared to traditional processors",
        "Processes information in parallel like the human brain",
        "Ideal for pattern recognition, sensory processing, and robotics",
        "Chips with millions of artificial neurons and synapses"
    ]
    
    for point in points:
        p = content_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(22)
        p.level = 0
        p.space_before = Pt(12)
        p.font.color.rgb = RGBColor(50, 50, 50)
    
    # Slide 4: DNA and Biological Computing
    slide4 = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide4.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # Title
    title_box = slide4.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "DNA and Biological Computing"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 102, 204)
    
    # Content
    content_box = slide4.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    points = [
        "Uses DNA molecules to store and process information",
        "Massive storage density: 1 gram of DNA can store 215 petabytes",
        "Performs billions of calculations simultaneously",
        "Potential for medical diagnostics and targeted drug delivery",
        "Environmentally sustainable computing alternative"
    ]
    
    for point in points:
        p = content_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(22)
        p.level = 0
        p.space_before = Pt(12)
        p.font.color.rgb = RGBColor(50, 50, 50)
    
    # Slide 5: The Future Landscape
    slide5 = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide5.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)
    
    # Title
    title_box = slide5.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "The Future Landscape"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 102, 204)
    
    # Content
    content_box = slide5.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(4.5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    points = [
        "Convergence of multiple computing paradigms",
        "Seamless integration of AI with quantum and neuromorphic systems",
        "Computers that adapt and learn like living organisms",
        "Solving humanity's greatest challenges: climate, disease, energy",
        "Computing becomes invisible, embedded in everything around us"
    ]
    
    for point in points:
        p = content_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(22)
        p.level = 0
        p.space_before = Pt(12)
        p.font.color.rgb = RGBColor(50, 50, 50)
    
    # Add closing text
    closing_box = slide5.shapes.add_textbox(Inches(2), Inches(6.2), Inches(6), Inches(0.6))
    closing_frame = closing_box.text_frame
    closing_frame.text = "The future of computing is limitless"
    closing_para = closing_frame.paragraphs[0]
    closing_para.font.size = Pt(26)
    closing_para.font.italic = True
    closing_para.font.color.rgb = RGBColor(0, 102, 204)
    closing_para.alignment = PP_ALIGN.CENTER
    
    # Save presentation
    output_file = "/vercel/sandbox/Future_Computers.pptx"
    prs.save(output_file)
    print(f"✓ Presentation created successfully: {output_file}")
    return output_file

if __name__ == "__main__":
    create_future_computers_presentation()
