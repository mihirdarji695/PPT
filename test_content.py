#!/usr/bin/env python3
"""
Test script to verify content generation for different summary levels
"""

from app import generate_fallback_plan, generate_slide_plan_with_chatgpt, generate_slide_plan

def test_fallback_plan():
    """Test the fallback plan generation"""
    print("🧪 Testing Fallback Plan Generation")
    print("=" * 50)
    
    test_text = "Artificial Intelligence in Healthcare: Applications, Benefits, and Future Trends"
    
    for level in ["concise", "detailed", "teaching"]:
        print(f"\n📊 Testing {level.upper()} level:")
        plan = generate_fallback_plan(test_text, 5, level, "general", "corporate")
        
        for i, slide in enumerate(plan):
            print(f"  Slide {i+1}: {slide['title']}")
            print(f"    Bullets: {len(slide['bullets'])} points")
            print(f"    Content: {slide['content'][:80]}...")
            print()

def test_ai_generation():
    """Test AI generation (if API keys are available)"""
    print("\n🤖 Testing AI Generation")
    print("=" * 50)
    
    test_text = "Machine Learning Fundamentals: From Theory to Practice"
    
    # Test with different summary levels
    for level in ["detailed", "teaching"]:
        print(f"\n📊 Testing {level.upper()} level with AI:")
        
        # Try ChatGPT first
        try:
            plan = generate_slide_plan_with_chatgpt(test_text, 5, level, "English", "general", "corporate")
            if plan:
                print(f"✅ ChatGPT generated {len(plan)} slides")
                for i, slide in enumerate(plan[:2]):  # Show first 2 slides
                    print(f"  Slide {i+1}: {slide.get('title', 'Untitled')}")
                    print(f"    Bullets: {len(slide.get('bullets', []))} points")
                    if slide.get('content'):
                        print(f"    Content: {slide['content'][:80]}...")
                    print()
            else:
                print("❌ ChatGPT generation failed")
        except Exception as e:
            print(f"❌ ChatGPT error: {e}")
        
        # Try Ollama
        try:
            plan = generate_slide_plan(test_text, 5, level, "English", "general", "corporate")
            if plan:
                print(f"✅ Ollama generated {len(plan)} slides")
                for i, slide in enumerate(plan[:2]):  # Show first 2 slides
                    print(f"  Slide {i+1}: {slide.get('title', 'Untitled')}")
                    print(f"    Bullets: {len(slide.get('bullets', []))} points")
                    if slide.get('content'):
                        print(f"    Content: {slide['content'][:80]}...")
                    print()
            else:
                print("❌ Ollama generation failed")
        except Exception as e:
            print(f"❌ Ollama error: {e}")

if __name__ == "__main__":
    print("🚀 Content Generation Test Suite")
    print("=" * 60)
    
    # Test fallback plan
    test_fallback_plan()
    
    # Test AI generation
    test_ai_generation()
    
    print("\n✅ Testing complete!")
    print("\n💡 If you're not getting detailed output, check:")
    print("   1. API keys are properly configured")
    print("   2. Summary level is set to 'detailed' or 'teaching'")
    print("   3. Network connectivity for AI APIs")
    print("   4. Console output for any error messages")

