# PDF to Word Converter
# Copyright (c) 2025 Pranaov S
# MIT License

import os
import io
import tempfile
from flask import Flask, request, render_template, flash, redirect, send_file, url_for
from werkzeug.utils import secure_filename

from pdf_to_docx import pdf_to_docx

app = Flask(__name__)
app.secret_key = "pdf_to_word_secret_key"

DEBUG_MODE = os.environ.get("DEBUG", "false").lower() == "true"

def process_pdf(input_pdf_path, output_docx_path, use_ocr=False):
    """Convert PDF to DOCX using pdfplumber or PaddleOCR."""
    if DEBUG_MODE:
        print(f"[DEBUG] Converting: {input_pdf_path} -> {output_docx_path}")
        print(f"[DEBUG] OCR mode: {use_ocr}")
    
    success = pdf_to_docx(input_pdf_path, output_docx_path, use_ocr=use_ocr)
    
    if not success:
        raise Exception("PDF conversion failed")
    
    if DEBUG_MODE:
        print(f"[DEBUG] Conversion complete")

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/convert', methods=['POST'])
def convert():
    if 'pdf_file' not in request.files:
        flash('No file part provided!')
        return redirect(url_for('index'))

    file = request.files['pdf_file']

    if file.filename == '':
        flash('No selected file!')
        return redirect(url_for('index'))

    if not file.filename.lower().endswith('.pdf'):
        flash('Please upload a PDF file.')
        return redirect(url_for('index'))

    # Get options
    high_accuracy = request.form.get('high_accuracy') == 'on'
    enable_debug = request.form.get('debug_mode') == 'on'
    use_ocr = high_accuracy  # Use OCR in high accuracy mode for scanned PDFs

    # Ensure the filename is completely safe
    safe_name = secure_filename(file.filename)
    base_name = os.path.splitext(safe_name)[0]
    if not base_name:
        base_name = "Document"
    download_name = f"Converted_{base_name}.docx"

    # Use temporary files
    fd_pdf, temp_pdf_path = tempfile.mkstemp(suffix=".pdf")
    os.close(fd_pdf)
    
    fd_docx, temp_docx_path = tempfile.mkstemp(suffix=".docx")
    os.close(fd_docx)

    try:
        # Save uploaded PDF
        file.save(temp_pdf_path)
        
        # Verify PDF was saved
        if not os.path.exists(temp_pdf_path) or os.path.getsize(temp_pdf_path) == 0:
            raise Exception("PDF file was not saved correctly")
        
        # Convert
        process_pdf(temp_pdf_path, temp_docx_path, use_ocr=use_ocr)

        # Verify DOCX was created
        if not os.path.exists(temp_docx_path):
            raise Exception("Conversion failed - no output file created")
        
        docx_size = os.path.getsize(temp_docx_path)
        if docx_size == 0:
            raise Exception("Conversion failed - output file is empty")
        
        # Read result into memory
        with open(temp_docx_path, 'rb') as f:
            docx_bytes = f.read()
        
        # Verify we got content
        if len(docx_bytes) < 1000:
            raise Exception(f"Output file too small ({len(docx_bytes)} bytes) - conversion may have failed")
        
        memory_file = io.BytesIO(docx_bytes)
        memory_file.seek(0)
        
        response = send_file(
            memory_file,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            as_attachment=True,
            download_name=download_name
        )
        response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"
        return response
        
    except Exception as e:
        flash(f"Conversion failed: {e}")
        return redirect(url_for('index'))
        
    finally:
        # if os.path.exists(temp_pdf_path):
        #     os.remove(temp_pdf_path)
        # if os.path.exists(temp_docx_path):
        #     os.remove(temp_docx_path)
        print(f"[DEBUG] Left files at {temp_pdf_path} and {temp_docx_path} for inspection")


if __name__ == '__main__':
    app.run(debug=True, port=5001)

@app.route('/favicon.ico')
def favicon():
    return '', 204