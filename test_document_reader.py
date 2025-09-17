#!/usr/bin/env python3
"""
Test script for document reading functionality
"""

import os
import io
from app import extract_text_from_document, process_document_content

def test_document_reading():
    """Test document reading with sample content."""
    print("🧪 Testing Document Reading Functionality")
    print("=" * 60)
    
    # Test with different document types
    test_cases = [
        {
            "name": "PDF Document",
            "filename": "sample.pdf",
            "content": b"Sample PDF content with multiple pages.\n\nPage 1: Introduction to AI\nPage 2: Machine Learning Basics\nPage 3: Deep Learning Applications"
        },
        {
            "name": "Word Document",
            "filename": "sample.docx", 
            "content": b"Sample Word document content.\n\n# Introduction\nThis is a sample document.\n\n## Key Points\n- Point 1\n- Point 2\n- Point 3"
        },
        {
            "name": "Text File",
            "filename": "sample.txt",
            "content": b"Sample text file content.\n\nIntroduction:\nThis document covers various topics.\n\nMain Topics:\n1. Topic A\n2. Topic B\n3. Topic C"
        },
        {
            "name": "RTF Document",
            "filename": "sample.rtf",
            "content": b"{\\rtf1\\ansi Sample RTF content.\\par\\par Introduction:\\par This is a sample RTF document.\\par\\par Main Topics:\\par 1. Topic A\\par 2. Topic B\\par 3. Topic C}"
        }
    ]
    
    for test_case in test_cases:
        print(f"\n📄 Testing {test_case['name']}:")
        print("-" * 40)
        
        # Create a file-like object
        file_obj = io.BytesIO(test_case['content'])
        
        try:
            # Extract text
            extracted_text = extract_text_from_document(file_obj, test_case['filename'])
            print(f"✅ Extraction successful")
            print(f"   Length: {len(extracted_text)} characters")
            print(f"   Preview: {extracted_text[:100]}...")
            
            # Process content
            processed_text = process_document_content(extracted_text, "detailed")
            print(f"✅ Processing successful")
            print(f"   Processed length: {len(processed_text)} characters")
            print(f"   Preview: {processed_text[:100]}...")
            
        except Exception as e:
            print(f"❌ Error: {e}")
        
        print()

def test_content_processing():
    """Test content processing with different summary levels."""
    print("\n🔧 Testing Content Processing")
    print("=" * 60)
    
    sample_text = """
    Artificial Intelligence in Healthcare
    
    Introduction:
    AI is revolutionizing healthcare through various applications.
    
    Key Applications:
    1. Medical Imaging Analysis
    2. Drug Discovery
    3. Personalized Treatment
    4. Predictive Analytics
    
    Benefits:
    - Improved accuracy
    - Faster diagnosis
    - Cost reduction
    - Better patient outcomes
    
    Future Trends:
    - Integration with IoT
    - Advanced machine learning
    - Real-time monitoring
    """
    
    for level in ["concise", "detailed", "teaching"]:
        print(f"\n📊 Testing {level.upper()} level processing:")
        print("-" * 40)
        
        processed = process_document_content(sample_text, level)
        print(f"   Original length: {len(sample_text)} characters")
        print(f"   Processed length: {len(processed)} characters")
        print(f"   Preview: {processed[:150]}...")
        print()

if __name__ == "__main__":
    print("🚀 Document Reader Test Suite")
    print("=" * 60)
    
    # Test document reading
    test_document_reading()
    
    # Test content processing
    test_content_processing()
    
    print("\n✅ Testing complete!")
    print("\n💡 To use the document reader in your app:")
    print("   1. Upload a PDF, DOCX, TXT, or RTF file")
    print("   2. The content will be automatically extracted and processed")
    print("   3. Choose 'Detailed' or 'Teaching' summary level for rich content")
    print("   4. Generate your presentation based on the document content")
