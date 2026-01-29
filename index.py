# pip install python-docx docx2pdf
# Also needs Microsoft Word installed (Windows / macOS)

from docx2pdf import convert
import os

def docx_to_pdf(input_path, output_path=None):
    """
    Convert single .docx file to .pdf
    Works best on Windows / macOS with Word installed
    """
    if output_path is None:
        output_path = os.path.splitext(input_path)[0] + ".pdf"
    
    try:
        convert(input_path, output_path)
        print(f"Converted: {input_path} → {output_path}")
        return True
    except Exception as e:
        print(f"Error: {e}")
        return False


# Usage examples:
docx_to_pdf("invoice-template.docx")

# Convert all docx files in a folder
# convert("folder_with_docx/")          # all docx → pdf in same folder
# convert("input/", "output/pdfs/")     # different output folder