# PDF to Word Converter

A Flask-based web application that converts PDF documents to Word (.docx) format while preserving layout, tables, and formatting.

## Features

- **Text Extraction** - Extracts text from PDF documents
- **Table Detection** - Automatically detects and converts PDF tables to Word tables
- **Page Structure** - Preserves original PDF page structure in the output
- **Web Interface** - Easy-to-use web UI for file uploads
- **CLI Support** - Command-line interface for batch conversions

## Project Structure

```
PDF CONVERTER/
├── app.py              # Flask web application
├── main.py            # CLI entry point
├── pdf_to_docx.py     # PDF to DOCX conversion (MIT)
├── requirements.txt   # Dependencies
├── LICENSE           # MIT License
└── templates/
    └── index.html    # Web UI template
```

## Tech Stack

| Component | Technology |
|-----------|------------|
| Web Framework | Flask (BSD) |
| PDF Processing | pdfplumber (MIT), pdfminer.six (MIT) |
| Word Generation | python-docx (MIT) |

## License Compliance

This project uses **only permissive open-source licenses**:

| License Type | Packages |
|-------------|----------|
| **MIT** | python-docx, Flask, pdfplumber, pdfminer.six, Pillow |
| **BSD** | Werkzeug |

### Safe for:

- ✅ Commercial use
- ✅ Academic use
- ✅ Private and enterprise projects
- ✅ Redistribution

## License

Copyright (c) 2025 Pranaov S

This project is licensed under the **MIT License** - see the [LICENSE](LICENSE) file for details.