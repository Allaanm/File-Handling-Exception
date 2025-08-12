import os
from docx import Document
import PyPDF2
from fpdf import FPDF  # For writing PDFs

def modify_file_content(content):
    """Example modification: Convert text to uppercase."""
    return content.upper()

def read_txt_with_fallback(path):
    """Read a .txt file with UTF-8 first, then fallback to cp1252."""
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return f.read()
    except UnicodeDecodeError:
        print("⚠ UTF-8 decoding failed. Retrying with Windows-1252 encoding...")
        with open(path, 'r', encoding='cp1252') as f:
            return f.read()

def write_txt(path, content):
    """Write text to a .txt file."""
    with open(path, 'w', encoding='utf-8') as f:
        f.write(content)

def read_docx(path):
    """Read text from a Word .docx file."""
    doc = Document(path)
    return "\n".join([para.text for para in doc.paragraphs])

def write_docx(path, content):
    """Write text to a Word .docx file."""
    doc = Document()
    for line in content.split("\n"):
        doc.add_paragraph(line)
    doc.save(path)

def read_pdf(path):
    """Read text from a PDF file."""
    text = ""
    with open(path, 'rb') as f:
        reader = PyPDF2.PdfReader(f)
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text

def write_pdf(path, content):
    """Write text to a PDF file."""
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Arial", size=12)
    for line in content.split("\n"):
        pdf.multi_cell(0, 10, line)
    pdf.output(path)

def main():
    backup_folder = "C:/Users/Allan/Documents"  # Change if needed
    filename = input("Enter the name of the file to read: ")

    # Check current directory first
    if os.path.exists(filename):
        full_path = filename
    else:
        # Check backup folder
        full_path = os.path.join(backup_folder, filename)
        if not os.path.exists(full_path):
            print(f"Error: '{filename}' not found in current folder or '{backup_folder}'.")
            return

    # Determine file type and read accordingly
    ext = os.path.splitext(full_path)[1].lower()
    try:
        if ext == ".txt":
            content = read_txt_with_fallback(full_path)
        elif ext == ".docx":
            content = read_docx(full_path)
        elif ext == ".pdf":
            content = read_pdf(full_path)
        else:
            print(f"Error: Unsupported file type '{ext}'. Only .txt, .docx, .pdf are supported.")
            return
    except Exception as e:
        print(f"Error reading file: {e}")
        return

    # Modify the content
    modified_content = modify_file_content(content)

    # Save modified version in same format
    new_filename = "modified_" + os.path.basename(filename)
    try:
        if ext == ".txt":
            write_txt(new_filename, modified_content)
        elif ext == ".docx":
            write_docx(new_filename, modified_content)
        elif ext == ".pdf":
            write_pdf(new_filename, modified_content)
        print(f"✅ Modified file saved as '{new_filename}'.")
    except IOError:
        print(f"Error: Could not write to '{new_filename}'.")

if __name__ == "__main__":
    main()