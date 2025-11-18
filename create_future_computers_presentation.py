#!/usr/bin/env python3
"""
Create a PowerPoint presentation about the future of computers
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def create_title_slide(prs, title, subtitle):
    """Create a title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_shape = slide.shapes.title
    subtitle_shape = slide.placeholders[1]
    
    title_shape.text = title
    subtitle_shape.text = subtitle
    
    # Style the title
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(54)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

def create_content_slide(prs, title, content_points):
    """Create a content slide with bullet points"""
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title_shape = slide.shapes.title
    body_shape = slide.placeholders[1]
    
    title_shape.text = title
    
    # Style the title
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(40)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Add content
    text_frame = body_shape.text_frame
    text_frame.clear()
    
    for i, point in enumerate(content_points):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = point
        p.level = 0
        p.font.size = Pt(20)
        p.space_after = Pt(12)

def create_section_slide(prs, section_title):
    """Create a section divider slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Add a text box for the section title
    left = Inches(1)
    top = Inches(3)
    width = Inches(8)
    height = Inches(2)
    
    textbox = slide.shapes.add_textbox(left, top, width, height)
    text_frame = textbox.text_frame
    text_frame.text = section_title
    
    # Style the section title
    p = text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(48)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    
    # Add background color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)

def main():
    # Create presentation
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Title Slide
    create_title_slide(
        prs,
        "The Future of Computing",
        "A Vision of Tomorrow's Technology\nBy Blackbox AI"
    )
    
    # Introduction
    create_content_slide(
        prs,
        "Introduction: Computing Evolution",
        [
            "From room-sized mainframes to pocket-sized smartphones",
            "Computing power doubles approximately every 18-24 months",
            "The next decade will bring transformative changes",
            "Integration of AI, quantum computing, and biotechnology",
            "Computing will become invisible yet omnipresent"
        ]
    )
    
    # Section 1: Quantum Computing
    create_section_slide(prs, "Quantum Computing Era")
    
    create_content_slide(
        prs,
        "Quantum Computing Revolution",
        [
            "Quantum computers will solve problems impossible for classical computers",
            "Drug discovery and molecular simulation in hours instead of years",
            "Breaking current encryption while enabling quantum-secure communications",
            "Optimization of complex systems: traffic, logistics, climate modeling",
            "Hybrid quantum-classical systems for practical applications"
        ]
    )
    
    # Section 2: AI Integration
    create_section_slide(prs, "AI-Powered Computing")
    
    create_content_slide(
        prs,
        "Artificial Intelligence Everywhere",
        [
            "AI assistants that truly understand context and intent",
            "Computers that anticipate needs before you ask",
            "Natural language as the primary interface",
            "AI-driven code generation and software development",
            "Personalized computing experiences that adapt to each user"
        ]
    )
    
    create_content_slide(
        prs,
        "Neural Interfaces",
        [
            "Brain-computer interfaces for direct thought control",
            "Augmented cognition enhancing human intelligence",
            "Seamless integration between biological and digital thinking",
            "Accessibility breakthroughs for people with disabilities",
            "New forms of communication and collaboration"
        ]
    )
    
    # Section 3: Hardware Evolution
    create_section_slide(prs, "Hardware Transformation")
    
    create_content_slide(
        prs,
        "Beyond Silicon",
        [
            "Photonic computing using light instead of electricity",
            "DNA-based storage with exabyte capacity in a sugar cube",
            "Neuromorphic chips mimicking human brain architecture",
            "Self-healing and self-assembling computer components",
            "Biodegradable and sustainable computing materials"
        ]
    )
    
    create_content_slide(
        prs,
        "Ubiquitous Computing",
        [
            "Computers embedded in every surface and object",
            "Smart dust: microscopic sensors everywhere",
            "Holographic displays replacing physical screens",
            "Wearable computing becomes invisible and comfortable",
            "The distinction between digital and physical worlds blurs"
        ]
    )
    
    # Section 4: Connectivity
    create_section_slide(prs, "Hyper-Connected World")
    
    create_content_slide(
        prs,
        "Next-Generation Networks",
        [
            "6G and beyond: terabit-per-second speeds",
            "Zero-latency communication enabling real-time global collaboration",
            "Satellite mesh networks providing universal internet access",
            "Quantum internet for unhackable communications",
            "Edge computing bringing processing power everywhere"
        ]
    )
    
    # Section 5: Applications
    create_section_slide(prs, "Transformative Applications")
    
    create_content_slide(
        prs,
        "Healthcare Revolution",
        [
            "Real-time health monitoring and disease prediction",
            "Personalized medicine based on individual genetic profiles",
            "AI-assisted surgery with nanobots",
            "Digital twins simulating your body for treatment planning",
            "Longevity research accelerated by computational biology"
        ]
    )
    
    create_content_slide(
        prs,
        "Education & Work",
        [
            "Immersive VR/AR learning environments",
            "AI tutors providing personalized education at scale",
            "Remote work indistinguishable from physical presence",
            "Automated routine tasks freeing humans for creative work",
            "Lifelong learning supported by adaptive AI systems"
        ]
    )
    
    create_content_slide(
        prs,
        "Environmental Solutions",
        [
            "Climate modeling with unprecedented accuracy",
            "AI-optimized renewable energy grids",
            "Computational design of carbon-capture technologies",
            "Smart cities reducing waste and energy consumption",
            "Precision agriculture feeding the world sustainably"
        ]
    )
    
    # Section 6: Challenges
    create_section_slide(prs, "Challenges Ahead")
    
    create_content_slide(
        prs,
        "Ethical & Social Considerations",
        [
            "Privacy in a world of ubiquitous sensors and AI",
            "Digital divide: ensuring equitable access to technology",
            "AI alignment: keeping artificial intelligence beneficial",
            "Job displacement and economic transformation",
            "Maintaining human agency and autonomy"
        ]
    )
    
    create_content_slide(
        prs,
        "Technical Challenges",
        [
            "Energy consumption of advanced computing systems",
            "Cybersecurity in increasingly complex systems",
            "Standardization across diverse computing platforms",
            "Quantum decoherence and error correction",
            "Balancing innovation with safety and reliability"
        ]
    )
    
    # Section 7: Vision
    create_section_slide(prs, "The Ultimate Vision")
    
    create_content_slide(
        prs,
        "Computing as a Human Right",
        [
            "Universal access to computational resources",
            "Technology amplifying human potential, not replacing it",
            "Computers as partners in solving humanity's greatest challenges",
            "Sustainable and ethical technology development",
            "A future where technology serves all of humanity"
        ]
    )
    
    create_content_slide(
        prs,
        "Timeline: Next 25 Years",
        [
            "2025-2030: Practical quantum computers, advanced AI assistants",
            "2030-2035: Neural interfaces mainstream, photonic computing",
            "2035-2040: Ubiquitous computing, AI-human collaboration",
            "2040-2045: Brain-computer symbiosis, molecular computing",
            "2045-2050: Computing transcends current imagination"
        ]
    )
    
    # Conclusion
    create_content_slide(
        prs,
        "Conclusion: Shaping Tomorrow",
        [
            "The future of computing is not predetermined—we create it",
            "Technology must be developed responsibly and inclusively",
            "Greatest opportunities lie in solving real human problems",
            "Collaboration between humans and AI will unlock new possibilities",
            "The best way to predict the future is to invent it"
        ]
    )
    
    # Final slide
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    left = Inches(1)
    top = Inches(3)
    width = Inches(8)
    height = Inches(2)
    
    textbox = slide.shapes.add_textbox(left, top, width, height)
    text_frame = textbox.text_frame
    text_frame.text = "Thank You\n\nThe Future is What We Make It"
    
    p = text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(48)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    
    # Save presentation
    output_file = "/vercel/sandbox/Future_of_Computing.pptx"
    prs.save(output_file)
    print(f"✓ Presentation created successfully: {output_file}")
    print(f"✓ Total slides: {len(prs.slides)}")

if __name__ == "__main__":
    main()
