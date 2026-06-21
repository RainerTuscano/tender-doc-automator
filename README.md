# Document Automation Pipeline

This project is a headless folder watcher and converter that automates the conversion of various document types to Markdown, and post-processes Excel files and Word quotations generated via n8n.

## Pipeline Workflow

1. **Folder Watcher (`watcher.py`)**: 
   - Watches `watched_input/` for new files (PDF, DOCX, XLSX, PPTX, TXT, CSV) and converts them to Markdown in `watched_output/`.
   - Sends the generated Markdown to an n8n webhook (`http://localhost:5678/webhook/tender-upload`).
   - Also watches `watched_excel/` for n8n-generated Excel files and applies formatting (logo, company name, colors, borders) in-place.
2. **n8n Workflow**:
   - Receives the Markdown file.
   - Processes the data (potentially via LLMs) and outputs an Excel file and JSON data for a Word quotation.
3. **Word Quotation Generator (`generate_quotation.js`)**:
   - Generates a 2-page cover letter (.docx) based on the JSON data outputted by n8n.

## Setup Instructions

### 1. Environment Variables
Create a `.env` file in the root directory based on the `.env.example` file. This file stores your webhook URL and company details (PII) so they are not hardcoded into the scripts.

### 2. Python Dependencies
Ensure you have Python 3.10+ installed.
```bash
pip install -r requirements.txt
```
*(Note: If the PDF OCR fallback is needed, you must install Tesseract OCR separately.)*

### 3. Node.js Dependencies
Ensure you have Node.js installed.
```bash
npm install
```

### 4. Running the Pipeline
You can start the components using the provided batch scripts:
- **`start_n8n.bat`**: Starts the local n8n instance.
- **`start_watcher.bat`**: Starts the python folder watcher.

*Note: You may need to edit the folder paths in `start_watcher.bat` to match your local deployment environment if you don't use the generic `%USERPROFILE%\Desktop\...` paths.*

## Folder Structure

- `converter/`: Python modules for parsing different file types (PDF, Word, Excel, PowerPoint, Text).
- `gui.py` / `main.py`: Optional graphical interface for manual file conversion.
- `watcher.py`: Main headless watcher script.
- `generate_quotation.js`: Node script for building the Word document from JSON.
- `start_watcher.bat` & `start_n8n.bat`: Startup scripts.
