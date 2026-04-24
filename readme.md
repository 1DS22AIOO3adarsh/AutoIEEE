# AutoIEEE: Intelligent IEEE Paper Processing & Formatting

AutoIEEE is a comprehensive web application that automates the process of extracting content from research papers, reformatting them according to IEEE standards, detecting plagiarism, and providing AI-powered peer review feedback.

## 🎯 Features

### Core Functionality
- **Document Extraction**: Extract text, images, and metadata from PDF and DOCX files
- **IEEE Formatting**: Automatically generate IEEE-compliant PDF papers with proper templates and styling
- **Author Management**: Add and manage multiple authors with department, organization, and location information
- **Image Preservation**: Automatically extract and embed images from source documents
- **Plagiarism Detection**: Scan generated papers for plagiarism using EdenAI's detection engines
- **AI Review**: Get detailed peer review feedback from Google Gemini AI covering formatting, content quality, and structure

### File Format Support
- **Input**: PDF, DOCX files
- **Output**: IEEE-formatted PDF with accompanying LaTeX sources, BibTeX references, and auxiliary files

## 🚀 Quick Start

### Prerequisites
- Python 3.8+
- Flask
- Dependencies listed in `requirements.txt`
- API Keys:
  - Google Gemini API (for AI review feature)
  - EdenAI API (for plagiarism detection)

### Installation

1. **Clone or navigate to the project directory**
```bash
cd AutoIEEE
```

2. **Create and activate a virtual environment** (optional but recommended)
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

3. **Install dependencies**
```bash
pip install flask python-docx PyMuPDF jinja2 google-generativeai python-dotenv requests
```

4. **Configure environment variables**

Create a `.env` file in the project root with the following variables:

```env
# Flask Configuration
FLASK_SECRET_KEY=your_secret_key_here
MAX_UPLOAD_MB=25

# Google Gemini API (for AI review)
GOOGLE_API_KEY=your_google_api_key_here
GEMINI_MODEL=gemini-2.5-flash

```

5. **Run the application**
```bash
python app.py
```

The application will start on `http://localhost:5000` (default Flask port).

## 📁 Project Structure

```
AutoIEEE/
├── app.py                 # Flask application and route handlers
├── engine.py              # PDF generation and LaTeX compilation engine
├── extractor.py           # Document content extraction from PDF/DOCX
├── plagiarism.py          # Plagiarism detection integration
├── reviewer.py            # AI-powered peer review using Google Gemini
├── templates/
│   ├── index.html         # Web interface for paper upload and author info
│   ├── download.html      # Results download page
│   └── ieee_base.tex      # IEEE LaTeX template
├── uploads/               # Temporary storage for uploaded files
├── output/                # Generated IEEE papers and processing artifacts
│   └── [job_id]/          # Individual job directories with results
├── test-papers/           # Sample papers for testing
└── readme.md              # This file
```

## 🔄 Workflow

### 1. **Upload & Extract**
- User uploads a PDF or DOCX file via the web interface
- User enters author information (name, department, organization, location, email)
- System extracts text content, images, and metadata
- Images are saved to the job's image directory

### 2. **Format & Generate**
- Extracted content is processed and cleaned (removing formatting artifacts, handling special characters)
- Content is mapped to IEEE paper structure (title, abstract, sections, references)
- LaTeX file is generated using the IEEE template
- PDF is compiled from LaTeX source using `xelatex`

### 3. **Quality Checks (Optional)**
- **Plagiarism Scan**: Upload final PDF to EdenAI for plagiarism detection
- **AI Review**: Submit PDF to Google Gemini for detailed peer review feedback

### 4. **Download Results**
- User downloads the generated IEEE-formatted PDF
- Optional: Download LaTeX source files, BibTeX references, and review reports

## 🛠️ Module Documentation

### `app.py` - Flask Application
Main web application that handles:
- File uploads and validation
- Session management
- Route handling for upload, processing, and download
- Author information form processing
- Job coordination and error handling

**Key Routes:**
- `GET/POST /` - Main upload page
- `/download/<job_id>/<filename>` - Download generated files
- `/plagiarism` - Plagiarism detection endpoint
- `/review` - AI review endpoint

### `engine.py` - PDF Generation
Handles LaTeX template processing and PDF compilation:
- LaTeX environment setup with Jinja2 templating
- Character normalization (handling mojibake and special characters)
- Superscript/subscript normalization for mathematical notation
- Unicode math symbol conversion to LaTeX commands
- PDF compilation via `xelatex` command
- BibTeX integration for reference formatting

### `extractor.py` - Content Extraction
Extracts structured content from PDF and DOCX files:
- Text extraction with heading detection
- Image extraction and organization
- Section structure preservation
- Author and reference extraction
- Handles PDF and DOCX format-specific quirks
- Cleans and normalizes extracted text

### `plagiarism.py` - Plagiarism Detection
Integrates with EdenAI for plagiarism scanning:
- PDF text extraction
- Multi-provider support (originalityai, copyscape, turnitin, etc.)
- Plagiarism report generation with similarity scores
- Request/response handling with EdenAI API

### `reviewer.py` - AI Peer Review
Uses Google Gemini API for intelligent review:
- PDF upload to Gemini for analysis
- Extracts formatting, content, and structure scores
- Provides detailed feedback on strengths and weaknesses
- Generates actionable improvement suggestions
- Fallback handling when API is unavailable

## 📊 Output Files

For each processed job, the following files are generated in `output/[job_id]/`:

- `final_paper.pdf` - Generated IEEE-formatted PDF
- `final_paper.tex` - LaTeX source code
- `final_paper.aux` - LaTeX auxiliary file
- `final_paper.bbl` - BibTeX processed bibliography
- `final_paper.blg` - BibTeX log file
- `references.bib` - Bibliography database
- `images/` - Extracted images from source document
- `tmp/` - Temporary processing files

## 🔐 Security Considerations

- Maximum file upload size: Configurable (default 25 MB)
- Files stored in isolated job directories with UUID-based naming
- Session validation using UUID pattern matching
- File type validation (PDF/DOCX only)
- Uploaded files sanitized with UUID-based filenames

## 🌐 Environment Variables Reference

| Variable | Default | Description |
|----------|---------|-------------|
| `FLASK_SECRET_KEY` | Random | Flask session encryption key |
| `MAX_UPLOAD_MB` | 25 | Maximum upload file size in MB |
| `GOOGLE_API_KEY` | - | Google Gemini API key (required for AI review) |
| `GEMINI_MODEL` | gemini-2.5-flash | Gemini model to use |
| `EDENAI_API_KEY` | - | EdenAI API key (required for plagiarism detection) |
| `EDENAI_PLAGIARISM_PROVIDER` | originalityai | Plagiarism detection provider |
| `EDENAI_TIMEOUT_SECONDS` | 90 | API request timeout |
| `PLAGIARISM_MIN_WORDS` | 50 | Minimum word count for plagiarism scan |

## 🐛 Troubleshooting

### Common Issues

**"LaTeX compilation failed"**
- Ensure `xelatex` is installed on your system
- Check that all required LaTeX packages are available
- Verify output directory permissions

**"PDF upload to AI failed"**
- Verify Google API key is correctly set
- Check internet connectivity
- Ensure PDF file is valid and not corrupted

**"Plagiarism API error"**
- Verify EdenAI API key is valid
- Check API quota and rate limits
- Ensure request timeout is sufficient for document size

**"Image extraction failed"**
- Verify PDF contains extractable images (not scanned/embedded)
- Check disk space in output directory
- Ensure proper file permissions

## 📝 IEEE Template Customization

The IEEE LaTeX template can be customized by editing `templates/ieee_base.tex`. The template uses Jinja2 syntax with these delimiters:
- `\VAR{variable}` - Variable substitution
- `\BLOCK{condition}` - Conditional blocks
- `\#{comment}` - Comments

## 🤝 Contributing

To extend AutoIEEE:

1. **Add new extraction methods**: Extend `extractor.py` with additional format support
2. **Customize formatting**: Modify `templates/ieee_base.tex` for different paper styles
3. **Integrate new APIs**: Follow the pattern in `plagiarism.py` and `reviewer.py`
4. **Enhance validation**: Add input validation in `app.py` route handlers

## 📄 License

This project processes academic papers and should be used in accordance with institutional policies on academic integrity and copyright.

## 🎓 Credits

Built with:
- Flask - Web framework
- python-docx - DOCX file handling
- PyMuPDF (fitz) - PDF processing
- Jinja2 - Template rendering
- Google Generative AI - AI review capabilities
- EdenAI - Plagiarism detection integration

## 📞 Support

For issues, questions, or feature requests, please review the troubleshooting section or check the application logs in the terminal where the Flask app is running.
