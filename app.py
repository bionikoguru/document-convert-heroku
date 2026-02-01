import os
import tempfile
from flask import Flask, request, jsonify, Response
from flask_cors import CORS
from datetime import datetime

# Import document processing libraries
try:
    import PyPDF2
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    from docx import Document
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    from pptx import Presentation
    PPTX_AVAILABLE = True
except ImportError:
    PPTX_AVAILABLE = False

try:
    import openpyxl
    XLSX_AVAILABLE = True
except ImportError:
    XLSX_AVAILABLE = False

app = Flask(__name__)
app.config['SECRET_KEY'] = 'document-converter-llm-optimized'
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max file size

# Enable CORS for all routes
CORS(app)

def clean_text(text):
    """Clean and format text for markdown - LLM optimized"""
    if not text:
        return ""
    import re
    # Remove extra whitespace but preserve paragraph structure
    text = re.sub(r'[ \t]+', ' ', text.strip())
    # Normalize line breaks - preserve double breaks for paragraphs
    text = re.sub(r'\n{3,}', '\n\n', text)
    return text

@app.route('/')
def index():
    """Serve the main application page"""
    return """
    <!DOCTYPE html>
    <html>
    <head>
        <title>Document Converter - LLM Knowledge Base Optimized</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <style>
            * { margin: 0; padding: 0; box-sizing: border-box; }
            body { 
                font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; 
                background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                min-height: 100vh;
                display: flex;
                align-items: center;
                justify-content: center;
            }
            .container { 
                background: white;
                border-radius: 20px;
                box-shadow: 0 20px 40px rgba(0,0,0,0.1);
                padding: 40px;
                max-width: 600px;
                width: 90%;
                text-align: center;
            }
            h1 { 
                color: #333;
                margin-bottom: 10px;
                font-size: 2.5em;
            }
            .subtitle {
                color: #666;
                margin-bottom: 30px;
                font-size: 1.1em;
            }
            .upload-area { 
                border: 3px dashed #ddd;
                padding: 40px;
                margin: 30px 0;
                border-radius: 15px;
                transition: all 0.3s ease;
                cursor: pointer;
            }
            .upload-area:hover { 
                border-color: #667eea;
                background: #f8f9ff;
            }
            .upload-area.dragover {
                border-color: #667eea;
                background: #f0f4ff;
                transform: scale(1.02);
            }
            .upload-icon {
                font-size: 3em;
                margin-bottom: 15px;
                color: #667eea;
            }
            .btn { 
                background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                color: white;
                padding: 15px 30px;
                border: none;
                border-radius: 25px;
                cursor: pointer;
                font-size: 1.1em;
                font-weight: 600;
                transition: all 0.3s ease;
                margin: 10px;
            }
            .btn:hover { 
                transform: translateY(-2px);
                box-shadow: 0 10px 20px rgba(102, 126, 234, 0.3);
            }
            .btn:disabled {
                opacity: 0.6;
                cursor: not-allowed;
                transform: none;
            }
            .status { 
                margin: 20px 0;
                padding: 15px;
                border-radius: 10px;
                font-weight: 500;
            }
            .success { 
                background: #d4edda;
                color: #155724;
                border: 1px solid #c3e6cb;
            }
            .error { 
                background: #f8d7da;
                color: #721c24;
                border: 1px solid #f5c6cb;
            }
            .info {
                background: #d1ecf1;
                color: #0c5460;
                border: 1px solid #bee5eb;
            }
            .features {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(100px, 1fr));
                gap: 15px;
                margin: 20px 0;
            }
            .feature {
                background: #f8f9fa;
                padding: 15px;
                border-radius: 10px;
                font-size: 0.9em;
                color: #495057;
            }
            .file-list {
                text-align: left;
                margin: 15px 0;
                padding: 15px;
                background: #f8f9fa;
                border-radius: 10px;
                max-height: 150px;
                overflow-y: auto;
            }
            .file-item {
                padding: 5px 0;
                border-bottom: 1px solid #dee2e6;
                font-size: 0.9em;
            }
            .file-item:last-child {
                border-bottom: none;
            }
            @media (max-width: 768px) {
                .container { padding: 20px; }
                h1 { font-size: 2em; }
                .upload-area { padding: 30px 20px; }
            }
        </style>
    </head>
    <body>
        <div class="container">
            <h1>🚀 Document Converter</h1>
            <p class="subtitle">LLM Knowledge Base Optimized</p>
            
            <div class="features">
                <div class="feature">📄 DOCX</div>
                <div class="feature">📊 XLSX</div>
                <div class="feature">📋 PDF</div>
                <div class="feature">🎯 PPTX</div>
                <div class="feature">📝 MD</div>
                <div class="feature">📄 TXT</div>
            </div>
            
            <div class="upload-area" onclick="document.getElementById('fileInput').click()">
                <div class="upload-icon">📁</div>
                <p><strong>Click here or drag files to upload</strong></p>
                <p>Supports: DOCX, PDF, XLSX, PPTX, MD, TXT files</p>
                <p style="font-size: 0.9em; color: #666; margin-top: 10px;">Max file size: 100MB</p>
                <input type="file" id="fileInput" multiple accept=".docx,.pdf,.xlsx,.pptx,.md,.markdown,.txt" style="display: none;">
            </div>
            
            <div id="fileList" class="file-list" style="display: none;"></div>
            
            <button class="btn" id="convertBtn" onclick="convertFiles()" disabled>Convert to Markdown</button>
            <button class="btn" onclick="clearFiles()" style="background: #6c757d;">Clear Files</button>
            
            <div id="status"></div>
            <div id="result"></div>
        </div>
        
        <script>
            let selectedFiles = [];
            
            function showStatus(message, type = 'info') {
                const status = document.getElementById('status');
                status.innerHTML = `<div class="${type}">${message}</div>`;
            }
            
            function updateFileList() {
                const fileList = document.getElementById('fileList');
                const convertBtn = document.getElementById('convertBtn');
                
                if (selectedFiles.length === 0) {
                    fileList.style.display = 'none';
                    convertBtn.disabled = true;
                    return;
                }
                
                // Calculate total size
                const totalSize = selectedFiles.reduce((sum, file) => sum + file.size, 0);
                const totalSizeMB = (totalSize / 1024 / 1024).toFixed(2);
                const maxSizeMB = 100;
                const percentUsed = ((totalSizeMB / maxSizeMB) * 100).toFixed(1);
                
                fileList.style.display = 'block';
                convertBtn.disabled = false;
                
                // Memory indicator with color coding
                let memoryColor = '#28a745'; // green
                if (percentUsed > 80) memoryColor = '#dc3545'; // red
                else if (percentUsed > 60) memoryColor = '#ffc107'; // yellow
                
                fileList.innerHTML = `
                    <div style="margin-bottom: 10px; padding: 10px; background: #e9ecef; border-radius: 5px;">
                        <strong>📊 Memory Usage:</strong> 
                        <span style="color: ${memoryColor}; font-weight: bold;">${totalSizeMB} MB / ${maxSizeMB} MB (${percentUsed}%)</span>
                        <div style="background: #dee2e6; height: 8px; border-radius: 4px; margin-top: 5px; overflow: hidden;">
                            <div style="background: ${memoryColor}; height: 100%; width: ${percentUsed}%; transition: width 0.3s ease;"></div>
                        </div>
                    </div>
                    <strong>Selected Files (${selectedFiles.length}):</strong>` + 
                    selectedFiles.map((file, index) => 
                        `<div class="file-item">📎 ${file.name} <span style="color: #6c757d;">(${(file.size / 1024 / 1024).toFixed(2)} MB)</span></div>`
                    ).join('');
            }
            
            function clearFiles() {
                selectedFiles = [];
                document.getElementById('fileInput').value = '';
                updateFileList();
                document.getElementById('status').innerHTML = '';
                document.getElementById('result').innerHTML = '';
            }
            
            function convertFiles() {
                if (selectedFiles.length === 0) {
                    showStatus('Please select files to convert', 'error');
                    return;
                }
                
                showStatus('🔄 Converting files... This may take a moment.', 'info');
                document.getElementById('convertBtn').disabled = true;
                
                const formData = new FormData();
                selectedFiles.forEach(file => {
                    formData.append('files', file);
                });
                
                fetch('/api/convert', {
                    method: 'POST',
                    body: formData
                })
                .then(response => {
                    if (response.ok) {
                        return response.blob();
                    }
                    throw new Error('Conversion failed');
                })
                .then(blob => {
                    showStatus('✅ Conversion completed successfully!', 'success');
                    
                    const url = window.URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = `knowledge_base_${new Date().toISOString().slice(0,10)}.md`;
                    document.body.appendChild(a);
                    a.click();
                    window.URL.revokeObjectURL(url);
                    document.body.removeChild(a);
                    
                    document.getElementById('result').innerHTML = 
                        '<div class="success">📥 Download started automatically!</div>';
                })
                .catch(error => {
                    showStatus('❌ Conversion failed. Please try again.', 'error');
                    console.error('Error:', error);
                })
                .finally(() => {
                    document.getElementById('convertBtn').disabled = false;
                });
            }
            
            // File input change handler - ACCUMULATE files instead of replacing
            document.getElementById('fileInput').addEventListener('change', function(e) {
                const newFiles = Array.from(e.target.files);
                // Add new files to existing array
                selectedFiles = selectedFiles.concat(newFiles);
                updateFileList();
                // Clear the input so same file can be added again if needed
                e.target.value = '';
            });
            
            // Drag and drop handlers
            const uploadArea = document.querySelector('.upload-area');
            
            uploadArea.addEventListener('dragover', (e) => {
                e.preventDefault();
                uploadArea.classList.add('dragover');
            });
            
            uploadArea.addEventListener('dragleave', (e) => {
                e.preventDefault();
                uploadArea.classList.remove('dragover');
            });
            
            uploadArea.addEventListener('drop', (e) => {
                e.preventDefault();
                uploadArea.classList.remove('dragover');
                // ACCUMULATE files instead of replacing
                const newFiles = Array.from(e.dataTransfer.files);
                selectedFiles = selectedFiles.concat(newFiles);
                updateFileList();
            });
        </script>
    </body>
    </html>
    """

@app.route('/api/health')
def health():
    """Health check endpoint"""
    available_features = ["MD", "TXT"]
    if PDF_AVAILABLE:
        available_features.append("PDF")
    if DOCX_AVAILABLE:
        available_features.append("DOCX")
    if PPTX_AVAILABLE:
        available_features.append("PPTX")
    if XLSX_AVAILABLE:
        available_features.append("XLSX")
    
    return jsonify({
        "status": "healthy", 
        "message": "Document Converter - LLM Optimized",
        "version": "3.0-llm-optimized",
        "features": available_features,
        "library_status": {
            "PyPDF2": PDF_AVAILABLE,
            "python-docx": DOCX_AVAILABLE,
            "python-pptx": PPTX_AVAILABLE,
            "openpyxl": XLSX_AVAILABLE
        }
    })

def create_llm_friendly_anchor(filename):
    """Create clean anchor links optimized for LLM navigation"""
    name = os.path.splitext(filename)[0]
    # Use simple lowercase with hyphens - easy for LLMs to parse
    anchor = name.lower().replace(' ', '-').replace('_', '-')
    # Remove any non-alphanumeric except hyphens
    anchor = ''.join(c for c in anchor if c.isalnum() or c == '-')
    # Remove multiple consecutive hyphens
    while '--' in anchor:
        anchor = anchor.replace('--', '-')
    anchor = anchor.strip('-')
    return anchor

def extract_text_content(file, file_ext):
    """Extract and clean text content - LLM optimized"""
    try:
        content = file.read().decode('utf-8', errors='ignore')
        
        # Preserve structure for LLM understanding
        lines = content.split('\n')
        cleaned_lines = []
        
        for line in lines:
            # Keep line structure but clean excessive whitespace
            line = line.rstrip()
            cleaned_lines.append(line)
        
        # Join preserving paragraph structure
        cleaned_content = '\n'.join(cleaned_lines)
        
        # Remove excessive blank lines but preserve paragraph breaks
        import re
        cleaned_content = re.sub(r'\n{4,}', '\n\n\n', cleaned_content)
        
        # No truncation for LLM - keep full content
        return cleaned_content
    except Exception as e:
        return f"[Error reading file content: {str(e)}]"

def process_pdf_file(temp_file_path):
    """Process PDF file - LLM optimized output"""
    try:
        with open(temp_file_path, 'rb') as pdf_file:
            pdf_reader = PyPDF2.PdfReader(pdf_file)
            text_content = []
            
            for page_num, page in enumerate(pdf_reader.pages):
                try:
                    page_text = page.extract_text()
                    if page_text.strip():
                        # Clean format for LLM
                        cleaned_text = clean_text(page_text)
                        text_content.append(f"### Page {page_num + 1}\n\n{cleaned_text}\n")
                except Exception:
                    text_content.append(f"### Page {page_num + 1}\n\n[Error extracting page content]\n")
            
            return '\n'.join(text_content) if text_content else "No text content could be extracted from this PDF."
    except Exception as e:
        return f"Error processing PDF: {str(e)}"

def process_docx_file(temp_file_path):
    """Process DOCX file - LLM optimized output"""
    try:
        doc = Document(temp_file_path)
        content_parts = []
        
        for paragraph in doc.paragraphs:
            text = paragraph.text.strip()
            if text:
                style_name = paragraph.style.name.lower()
                # Preserve heading hierarchy for LLM understanding
                if 'heading 1' in style_name or 'title' in style_name:
                    content_parts.append(f"## {text}\n")
                elif 'heading 2' in style_name:
                    content_parts.append(f"### {text}\n")
                elif 'heading 3' in style_name:
                    content_parts.append(f"#### {text}\n")
                else:
                    content_parts.append(f"{text}\n")
        
        # Process tables with clear structure
        for table in doc.tables:
            content_parts.append("\n")
            for i, row in enumerate(table.rows):
                row_data = [cell.text.strip() for cell in row.cells]
                content_parts.append("| " + " | ".join(row_data) + " |")
                if i == 0:  # Add header separator
                    content_parts.append("| " + " | ".join(["---"] * len(row_data)) + " |")
            content_parts.append("\n")
        
        return '\n'.join(content_parts) if content_parts else "No text content found in this DOCX file."
    except Exception as e:
        return f"Error processing DOCX: {str(e)}"

def process_pptx_file(temp_file_path):
    """Process PPTX file - LLM optimized output"""
    try:
        prs = Presentation(temp_file_path)
        content_parts = []
        
        for slide_num, slide in enumerate(prs.slides, 1):
            content_parts.append(f"### Slide {slide_num}\n")
            
            slide_content = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    text = shape.text.strip()
                    if text:
                        # Preserve text structure
                        slide_content.append(text)
            
            if slide_content:
                content_parts.append('\n'.join(slide_content))
            else:
                content_parts.append("[No text content found on this slide]")
            
            # Extract speaker notes
            if slide.has_notes_slide:
                notes_slide = slide.notes_slide
                notes_text = ""
                for shape in notes_slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        notes_text += shape.text.strip() + " "
                
                if notes_text.strip():
                    content_parts.append(f"\n**Speaker Notes:** {notes_text.strip()}")
            
            content_parts.append("\n")
        
        return '\n'.join(content_parts) if content_parts else "No text content found in this PPTX file."
    except Exception as e:
        return f"Error processing PPTX: {str(e)}"

def process_xlsx_file(temp_file_path):
    """Process XLSX file - LLM optimized output"""
    try:
        workbook = openpyxl.load_workbook(temp_file_path, data_only=True)
        content_parts = []
        
        for sheet_name in workbook.sheetnames:
            worksheet = workbook[sheet_name]
            content_parts.append(f"### Sheet: {sheet_name}\n")
            
            table_data = []
            for row in worksheet.iter_rows(values_only=True):
                if any(cell is not None for cell in row):
                    row_data = [str(cell).strip() if cell is not None else "" for cell in row]
                    table_data.append(row_data)
            
            if table_data:
                max_cols = max(len(row) for row in table_data)
                for i, row in enumerate(table_data):
                    while len(row) < max_cols:
                        row.append("")
                    
                    content_parts.append("| " + " | ".join(row) + " |")
                    
                    if i == 0:
                        content_parts.append("| " + " | ".join(["---"] * max_cols) + " |")
            else:
                content_parts.append("*No data found in this sheet*")
            
            content_parts.append("\n")
        
        return '\n'.join(content_parts) if content_parts else "No data found in this XLSX file."
    except Exception as e:
        return f"Error processing XLSX: {str(e)}"

def process_document_file(file, file_ext):
    """Process document files with LLM-optimized extraction"""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=file_ext) as temp_file:
            file.seek(0)
            temp_file.write(file.read())
            temp_file_path = temp_file.name
        
        try:
            if file_ext == '.pdf' and PDF_AVAILABLE:
                return process_pdf_file(temp_file_path)
            elif file_ext == '.docx' and DOCX_AVAILABLE:
                return process_docx_file(temp_file_path)
            elif file_ext == '.pptx' and PPTX_AVAILABLE:
                return process_pptx_file(temp_file_path)
            elif file_ext == '.xlsx' and XLSX_AVAILABLE:
                return process_xlsx_file(temp_file_path)
            else:
                return f"Processing library for {file_ext} files not available in this deployment."
        
        finally:
            try:
                os.unlink(temp_file_path)
            except:
                pass
    
    except Exception as e:
        return f"Error processing {file_ext} file: {str(e)}"

@app.route('/api/convert', methods=['POST'])
def convert_files():
    """Convert uploaded files to LLM-optimized markdown knowledge base"""
    try:
        if 'files' not in request.files:
            return jsonify({"error": "No files uploaded"}), 400
        
        files = request.files.getlist('files')
        if not files or all(f.filename == '' for f in files):
            return jsonify({"error": "No files selected"}), 400
        
        # Create LLM-optimized markdown output
        markdown_content = f"""# Knowledge Base

> Generated on {datetime.now().strftime('%Y-%m-%d')}  
> Total documents: {len(files)}

## Contents

"""
        
        file_contents = []
        supported_text_extensions = {'.txt', '.md', '.markdown', '.csv', '.json', '.xml', '.html', '.css', '.js', '.py', '.java', '.cpp', '.c', '.h', '.log', '.conf', '.cfg', '.ini', '.yml', '.yaml'}
        document_extensions = {'.pdf', '.docx', '.pptx', '.xlsx'}
        
        # First pass: create table of contents with clean structure
        for i, file in enumerate(files, 1):
            if file.filename:
                filename = file.filename
                anchor = create_llm_friendly_anchor(filename)
                markdown_content += f"{i}. [{filename}](#{anchor})\n"
        
        markdown_content += "\n---\n\n"
        
        # Second pass: process file contents with LLM-optimized structure
        for i, file in enumerate(files, 1):
            if file.filename:
                filename = file.filename
                file_ext = os.path.splitext(filename)[1].lower()
                anchor = create_llm_friendly_anchor(filename)
                
                file.seek(0)
                
                try:
                    if file_ext in supported_text_extensions:
                        content = extract_text_content(file, file_ext)
                        
                        # Language detection for code blocks
                        language_map = {
                            '.py': 'python', '.js': 'javascript', '.html': 'html',
                            '.css': 'css', '.java': 'java', '.cpp': 'cpp',
                            '.c': 'c', '.json': 'json', '.xml': 'xml',
                            '.yml': 'yaml', '.yaml': 'yaml', '.md': 'markdown', '.txt': 'text'
                        }
                        
                        code_lang = language_map.get(file_ext, 'text')
                        
                        # LLM-friendly format with clear document boundaries
                        file_contents.append(f"""## {filename} {{#{anchor}}}

```{code_lang}
{content}
```

---

""")
                    elif file_ext in document_extensions:
                        content = process_document_file(file, file_ext)
                        
                        # LLM-friendly format with clear structure
                        file_contents.append(f"""## {filename} {{#{anchor}}}

{content}

---

""")
                    else:
                        file_size = len(file.read())
                        file_contents.append(f"""## {filename} {{#{anchor}}}

**File Type:** {file_ext.upper()}  
**Size:** {file_size:,} bytes

*Binary file - content extraction not supported for this file type*

---

""")
                        
                except Exception as e:
                    file_contents.append(f"""## {filename} {{#{anchor}}}

**Error:** Could not process file

```
{str(e)}
```

---

""")
        
        # Combine all content with clear structure for LLM parsing
        final_content = markdown_content + "".join(file_contents)
        
        # Add metadata footer for LLM context
        final_content += f"""
---

## Metadata

- **Generated:** {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
- **Documents Processed:** {len(files)}
- **Format:** Markdown (LLM-optimized)
- **Purpose:** Knowledge Base / RAG System
"""
        
        # Return as downloadable file
        return Response(
            final_content,
            mimetype='text/markdown',
            headers={'Content-Disposition': f'attachment; filename=knowledge_base_{datetime.now().strftime("%Y%m%d_%H%M%S")}.md'}
        )
        
    except Exception as e:
        return jsonify({"error": f"Conversion failed: {str(e)}"}), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
