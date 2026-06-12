# PDF Tools & File Converter (Django)

A powerful, full-featured web-based document conversion and PDF processing suite built using Django. This application provides users with an easy-to-use interface to merge, split, compress, protect, edit, and convert files between multiple formats (Word, Excel, PowerPoint, HTML, Images, Audio, and OCR).

---

## 🌟 Key Features

### 🔧 PDF Utilities
* **Merge PDFs**: Combine multiple PDF documents into a single file in a preferred order.
* **Split PDF**: Extract specific pages or split a PDF into separate files.
* **Compress PDF**: Optimize and reduce the file size of PDF documents.
* **Edit PDF**: Make inline edits and changes to PDF documents.
* **Protect & Unlock PDF**: Encrypt PDFs with a password or remove security restrictions from protected documents.
* **Watermark PDF**: Add text or image watermarks to PDFs, or remove existing watermarks.
* **Extract Text**: Extract copyable raw text from PDF files.

### 🔄 Document Conversions
* **To PDF**: Convert Word (`.docx`), Excel (`.xlsx`), PowerPoint (`.pptx`), HTML files, URLs, and Images (`.png`, `.jpg`, `.jpeg`) to PDF.
* **From PDF**: Convert PDF documents to editable Word documents, Excel spreadsheets, PowerPoint slideshows, or high-quality Images.
* **Image Converter**: Convert images between formats (JPEG, PNG, WEBP, etc.).

### 🎙️ Advanced Features
* **OCR PDF**: Perform Optical Character Recognition on scanned PDFs using Tesseract OCR to extract editable text.
* **PDF to Audio**: Convert PDF content into audio books/tracks using pyttsx3 Text-to-Speech (TTS).

---

## 🛠️ Tech Stack & Key Libraries

* **Backend**: [Django 5.x](https://www.djangoproject.com/)
* **PDF Manipulation**: `PyPDF2`, `PyMuPDF` (`fitz`), `reportlab`
* **File Conversions**: `pdf2docx`, `pdf2image`, `img2pdf`, `xhtml2pdf`, `comtypes`, `pywin32`
* **OCR**: `pytesseract` (Tesseract OCR wrapper)
* **Text-to-Speech**: `pyttsx3`
* **Data & Office processing**: `pandas`, `openpyxl`, `python-docx`, `python-pptx`
* **Styling**: Bootstrap 4, Django Crispy Forms

---

## 📋 Prerequisites & Local Configuration

Since this application performs system-level file operations (such as converting MS Office documents using COM wrappers and processing scanned images), certain dependencies must be installed on your host system:

### 1. External Binaries (Windows Setup)
Configure the path to these binaries in your [settings.py](file:///c:/Users/UNK9TSI002M4416294/pdf_tools/pdf_processor/settings.py):

* **Poppler**: Required by `pdf2image` to convert PDFs to image formats.
  * *Default Path configured in settings*: `C:\poppler-24.08.0\Library\bin`
* **Tesseract OCR**: Required for reading text from scanned PDFs.
  * *Default Path configured in settings*: `C:\Program Files\Tesseract-OCR`
* **Microsoft Office**: Word/Excel/PowerPoint to PDF conversions rely on Windows COM automation (via `comtypes` / `pywin32`) and require Microsoft Office to be installed on the hosting server.

---

## 🚀 Installation & Getting Started

Follow these steps to run the project locally:

### 1. Clone & Navigate
```bash
git clone <repository_url>
cd pdf_tools
```

### 2. Set Up a Virtual Environment
Create and activate a Python virtual environment:
```bash
# Create
python -m venv .venv

# Activate (Windows)
.venv\Scripts\activate

# Activate (macOS/Linux)
source .venv/bin/activate
```

### 3. Install Dependencies
```bash
pip install -r requirements.txt
```

### 4. Database Migrations
Set up the SQLite database and run Django migrations:
```bash
python manage.py migrate
```

### 5. Run the Server
Launch the local development server:
```bash
python manage.py runserver
```
Once started, open your web browser and navigate to `http://127.0.0.1:8000/`.

---

## 📂 Project Structure

```text
pdf_tools/
│
├── db.sqlite3                # SQLite database file
├── manage.py                  # Django administrative script
├── requirements.txt           # Project dependencies
│
├── pdf_processor/             # Django project configuration folder
│   ├── __init__.py
│   ├── settings.py            # Global project configurations (Secret key, apps, Poppler/Tesseract paths)
│   ├── urls.py                # Main project routing
│   └── wsgi.py / asgi.py      # WSGI/ASGI entrypoints
│
└── tools/                     # Django app containing core features
    ├── static/                # Static assets (custom CSS, JS, images)
    ├── templates/tools/       # HTML page templates for each tool
    ├── urls.py                # Application-specific routing mapping paths to views
    ├── views.py               # Main file operations, conversions and PDF logic
    └── models.py              # Database models (if any)
```

---

## 📄 License
This project is open-source and available under the MIT License.