---
name: "pdf-extractor"
description: "Extracts text content from PDF files and identifies core knowledge points. Invoke when user needs to extract text from PDF files or analyze PDF content."
---

# PDF Extractor Skill

This skill provides comprehensive PDF text extraction capabilities with intelligent knowledge point identification.

## Features

### Text Extraction Methods
1. **PyPDF2 Library** - Primary extraction method for text-based PDFs
2. **pdfplumber Library** - Advanced extraction with better layout preservation
3. **System Tools** - Fallback methods using PowerShell and command-line tools
4. **Binary Analysis** - Raw text extraction from binary PDF data

### Knowledge Point Identification
- Automatic section detection based on heading patterns
- Content analysis for key concepts and important information
- Structured organization of extracted content

### Output Formats
- **HTML Document** - Word-compatible format with styling
- **Text Document** - Plain text format for easy reading
- **Structured Data** - JSON format for programmatic use

## Usage Guidelines

### When to Use This Skill
- Extract text from any PDF file format
- Analyze PDF content for core knowledge points
- Convert PDF content to editable formats
- Process scanned PDFs with OCR capabilities

### Input Requirements
- PDF file path (local or network path)
- Optional: Specific pages or sections to extract
- Optional: Target output format preferences

### Output Structure
```
├── Extracted Text Content
├── Identified Knowledge Points
│   ├── Section Headings
│   ├── Key Concepts
│   └── Important Information
└── Formatted Documents
    ├── HTML (Word-compatible)
    ├── Text
    └── JSON (structured data)
```

## Implementation Details

### Core Functions

#### 1. Text Extraction
```python
def extract_pdf_text(pdf_path):
    """Extracts text from PDF using multiple methods"""
    # Try PyPDF2 first
    # Fallback to pdfplumber
    # Use system tools as last resort
    # Binary analysis for difficult files
```

#### 2. Content Analysis
```python
def analyze_content(text):
    """Analyzes extracted text for structure and importance"""
    # Detect headings and sections
    # Identify key concepts
    # Rank content by importance
    # Organize into knowledge points
```

#### 3. Document Generation
```python
def create_documents(content, output_path):
    """Creates formatted output documents"""
    # Generate HTML with styling
    # Create plain text version
    # Optionally create JSON structure
```

### Error Handling
- **File Access Issues** - Check permissions and file existence
- **Encrypted PDFs** - Provide decryption options
- **Scanned PDFs** - Suggest OCR solutions
- **Corrupted Files** - Validate PDF structure

## Best Practices

### For Text-based PDFs
1. Use PyPDF2 for standard PDFs
2. Use pdfplumber for complex layouts
3. Preserve original formatting when possible

### For Scanned PDFs
1. Recommend OCR tools first
2. Extract images for manual processing
3. Provide alternative extraction methods

### For Large PDFs
1. Process in chunks to avoid memory issues
2. Provide progress indicators
3. Allow selective page extraction

## Integration Examples

### Basic Usage
```python
# Extract text from PDF
pdf_path = "document.pdf"
extracted_text = extract_pdf_text(pdf_path)

# Analyze for knowledge points
knowledge_points = analyze_content(extracted_text)

# Create output documents
create_documents(knowledge_points, "output/")
```

### Advanced Usage
```python
# Extract specific pages only
extracted_text = extract_pdf_text(pdf_path, pages=[1, 3, 5])

# Custom analysis parameters
knowledge_points = analyze_content(extracted_text, 
                                  min_section_length=200,
                                  importance_threshold=0.7)

# Multiple output formats
create_documents(knowledge_points, "output/", 
                formats=['html', 'txt', 'json'])
```

## Troubleshooting

### Common Issues
1. **No text extracted** - File may be scanned or encrypted
2. **Garbled text** - Encoding issues or corrupted file
3. **Missing content** - Complex layouts may not be fully captured

### Solutions
1. Try alternative extraction methods
2. Check file encoding and structure
3. Use specialized PDF tools for complex files

## Dependencies

### Required Libraries
- PyPDF2 (primary extraction)
- pdfplumber (advanced extraction)
- python-docx (Word document creation)

### Optional Libraries
- OCR tools for scanned PDFs
- Image processing libraries
- Advanced text analysis tools

This skill provides a comprehensive solution for PDF text extraction and knowledge point identification, handling various PDF formats and providing multiple output options.