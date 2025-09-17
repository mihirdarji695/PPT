# Document Reader for PowerPoint Generator

## Overview
Your PowerPoint generator now supports reading various document formats and automatically creating presentations based on the document content.

## Supported Document Formats

### 1. PDF Files (.pdf)
- **Best for**: Research papers, reports, academic documents
- **Features**: 
  - Page-by-page text extraction
  - Preserves document structure
  - Handles complex layouts

### 2. Word Documents (.docx)
- **Best for**: Business documents, proposals, reports
- **Features**:
  - Paragraph extraction
  - Table content extraction
  - Preserves formatting structure

### 3. Text Files (.txt)
- **Best for**: Simple documents, notes, outlines
- **Features**:
  - Multiple encoding support (UTF-8, Latin-1, CP1252, ISO-8859-1)
  - Clean text extraction
  - Handles various line endings

### 4. RTF Files (.rtf)
- **Best for**: Formatted documents, rich text
- **Features**:
  - Basic RTF formatting removal
  - Clean text extraction
  - Preserves content structure

## How to Use

### 1. Upload Document
1. Go to your PowerPoint generator
2. Scroll to the "Upload Document" section
3. Click "Choose File" or drag and drop your document
4. Supported formats: PDF, DOCX, TXT, RTF

### 2. Configure Settings
- **Summarization Level**: Choose "Detailed" or "Teaching" for rich content
- **Presentation Type**: Select appropriate type (General, Pitch, Lecture, etc.)
- **Number of Slides**: Set based on document length
- **Theme**: Choose visual theme

### 3. Generate Presentation
- Click "Generate Professional Presentation"
- The system will:
  - Extract text from your document
  - Process and structure the content
  - Generate detailed slides based on the content
  - Create a professional PowerPoint file

## Content Processing Features

### Automatic Content Enhancement
The system automatically enhances your document content by:

1. **Structure Detection**: Identifies headings and key sections
2. **Content Analysis**: Analyzes topics and themes
3. **Summary Level Adaptation**:
   - **Concise**: Key points only (3-5 bullets per slide)
   - **Detailed**: Comprehensive content (5-8 bullets per slide)
   - **Teaching**: Educational format with examples and explanations

### Document-Specific Processing
- **PDFs**: Preserves page structure and formatting
- **Word Docs**: Extracts from paragraphs and tables
- **Text Files**: Handles various encodings and formats
- **RTF Files**: Removes formatting while preserving content

## Best Practices

### For Better Results:
1. **Use Well-Structured Documents**: Documents with clear headings work best
2. **Choose Appropriate Summary Level**: 
   - Use "Detailed" for comprehensive presentations
   - Use "Teaching" for educational content
3. **Document Length**: Longer documents (2+ pages) generate better presentations
4. **Clear Content**: Well-written documents produce better slide content

### Document Preparation Tips:
- Use clear headings and subheadings
- Include bullet points and lists
- Add examples and case studies
- Structure content logically

## Testing Your Documents

### Test Document Processing:
Visit: `http://localhost:5000/test-document`
- Upload a document to test processing
- See extracted content preview
- View sample slide generation

### Test Content Generation:
Visit: `http://localhost:5000/test-content`
- Test different summary levels
- See sample slide plans
- Check AI generation status

## Troubleshooting

### Common Issues:

1. **"Unsupported file format"**
   - Ensure file extension is .pdf, .docx, .txt, or .rtf
   - Check file is not corrupted

2. **"Document appears to be empty"**
   - Document may be image-based (PDFs with scanned text)
   - Try converting to text format first

3. **Poor content quality**
   - Use "Detailed" or "Teaching" summary level
   - Ensure document has substantial text content
   - Check document structure and formatting

4. **Encoding issues (TXT files)**
   - System tries multiple encodings automatically
   - Save as UTF-8 if possible

### Error Messages:
- **"Error reading [format]"**: Document may be corrupted or password-protected
- **"Unsupported file format"**: File type not supported
- **"Document processing error"**: General processing issue

## API Endpoints

### Document Processing:
- `POST /test-document`: Test document processing
- `POST /`: Main presentation generation with document upload

### Content Testing:
- `GET /test-content`: Test content generation
- `GET /api-status`: Check API status

## Dependencies

Make sure you have these packages installed:
```
pip install python-docx PyPDF2 python-pptx Flask requests
```

## Examples

### Example 1: Research Paper to Presentation
1. Upload a PDF research paper
2. Select "Detailed" summary level
3. Choose "Lecture" presentation type
4. Generate 10-15 slides
5. Result: Comprehensive academic presentation

### Example 2: Business Report to Pitch Deck
1. Upload a Word business report
2. Select "Concise" summary level
3. Choose "Pitch" presentation type
4. Generate 8-12 slides
5. Result: Executive summary presentation

### Example 3: Training Manual to Educational Slides
1. Upload a text training manual
2. Select "Teaching" summary level
3. Choose "Training" presentation type
4. Generate 15-20 slides
5. Result: Step-by-step educational presentation

## Support

If you encounter issues:
1. Check the console output for error messages
2. Test with the provided test endpoints
3. Ensure all dependencies are installed
4. Verify document format and content quality
