#!/usr/bin/env python3
"""
Demo script to showcase professional styling capabilities
"""

from app import build_ppt_from_plan, PROFESSIONAL_COLORS, FONT_SETTINGS

def demo_professional_styling():
    """Demonstrate the professional styling with sample content."""
    
    # Sample presentation plan
    sample_plan = [
        {
            "title": "Introduction to AI",
            "bullets": [
                "What is Artificial Intelligence?",
                "History and Evolution",
                "Current Applications",
                "Future Possibilities"
            ],
            "content": ""
        },
        {
            "title": "Key Technologies",
            "bullets": [
                "Machine Learning",
                "Deep Learning",
                "Natural Language Processing",
                "Computer Vision"
            ],
            "content": ""
        },
        {
            "title": "Business Impact",
            "bullets": [
                "Automation and Efficiency",
                "Data-Driven Decisions",
                "Customer Experience",
                "Competitive Advantage"
            ],
            "content": ""
        }
    ]
    
    print("🎨 Professional Styling Demo")
    print("=" * 40)
    print(f"Primary Color: RGB{PROFESSIONAL_COLORS['primary']}")
    print(f"Accent Color: RGB{PROFESSIONAL_COLORS['accent']}")
    print(f"Title Font: {FONT_SETTINGS['title']['name']} {FONT_SETTINGS['title']['size']}")
    print(f"Body Font: {FONT_SETTINGS['body']['name']} {FONT_SETTINGS['body']['size']}")
    print()
    
    # Generate presentations with different templates
    templates = ["default", "modern", "minimal"]
    
    for template in templates:
        print(f"📊 Generating {template.title()} template...")
        try:
            ppt_buffer = build_ppt_from_plan(sample_plan, template)
            
            # Save the presentation
            filename = f"demo_{template}_styling.pptx"
            with open(filename, "wb") as f:
                f.write(ppt_buffer.getvalue())
            
            print(f"✅ Saved: {filename}")
            
        except Exception as e:
            print(f"❌ Error generating {template} template: {e}")
    
    print("\n🎯 Demo completed! Check the generated .pptx files to see the styling.")
    print("\nKey Features:")
    print("• Professional color palette with consistent branding")
    print("• Typography hierarchy (Calibri font family)")
    print("• Template-specific accent elements")
    print("• 16:9 aspect ratio for modern displays")
    print("• Automatic slide structure and formatting")

if __name__ == "__main__":
    demo_professional_styling()
