# Copyright (c) 2025 Pranaov S
# MIT License

import argparse
from pdf_to_docx import pdf_to_docx


def main():
    parser = argparse.ArgumentParser(description="PDF to Word Converter")
    parser.add_argument("input_pdf", help="Path to the input PDF file")
    parser.add_argument("output_docx", nargs="?", default="output.docx", help="Output Word document")
    args = parser.parse_args()

    print(f"Converting: {args.input_pdf} -> {args.output_docx}")

    try:
        success = pdf_to_docx(args.input_pdf, args.output_docx)
        if success:
            print("SUCCESS")
        else:
            print("Conversion failed")
            exit(1)
    except Exception as e:
        print(f"Conversion failed: {e}")
        exit(1)


if __name__ == "__main__":
    main()