from docx import Document
import os

def read_document(file_path):
    """Read a Word document and return the Document object."""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"The file {file_path} does not exist.")
    return Document(file_path)

def write_document(doc, file_path):
    """Save the Document object to a specified file path."""
    doc.save(file_path)

def extract_text_from_paragraphs(doc):
    """Extract text from all paragraphs in the document."""
    return [para.text for para in doc.paragraphs if para.text.strip()]

def clear_blank_paragraphs(doc):
    """Remove blank paragraphs from the document."""
    for para in list(doc.paragraphs):
        if not para.text.strip():
            p = para._element
            p.getparent().remove(p)