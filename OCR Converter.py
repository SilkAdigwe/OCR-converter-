import os
from pdf2image import convert_from_path
import pytesseract
from docx import Document

# Specify the path to tesseract executable if not in PATH
# Uncomment and modify the path if needed
# pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

def ocr_pdf_to_docx(pdf_path, output_docx_path, dpi=300):
    """
    Convert PDF to DOCX using OCR.

    Args:
        pdf_path (str): Path to the input PDF file.
        output_docx_path (str): Path to save the output DOCX file.
        dpi (int): DPI for image conversion (higher = better quality, slower).
    """
    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"PDF file '{pdf_path}' not found.")

    try:
        print("Converting PDF to images...")
        pages = convert_from_path(pdf_path, dpi)
        print(f"Converted {len(pages)} pages.")
    except Exception as e:
        raise RuntimeError(f"Error converting PDF to images: {e}")

    doc = Document()
    doc.add_heading("OCR Extracted Text from PDF", level=1)

    for i, page in enumerate(pages):
        try:
            print(f"Processing page {i+1}...")
            text = pytesseract.image_to_string(page)
            doc.add_heading(f"Page {i+1}", level=2)
            doc.add_paragraph(text)
        except Exception as e:
            print(f"Error processing page {i+1}: {e}")
            doc.add_paragraph(f"Error extracting text from page {i+1}: {e}")

    try:
        doc.save(output_docx_path)
        print(f"Saved output to '{output_docx_path}'")
    except Exception as e:
        raise RuntimeError(f"Error saving DOCX file: {e}")

if __name__ == "__main__":
    pdf_path = "book.pdf"
    output_path = "book_output.docx"
    try:
        ocr_pdf_to_docx(pdf_path, output_path)
        print("OCR conversion completed successfully.")
    except Exception as e:
        print(f"Error: {e}")
