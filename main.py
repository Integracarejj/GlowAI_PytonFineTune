import os
from extractor import ViolationExtractor
from formatter import DocumentFormatter
from responsible_party import update_responsible_party_titles
from utils import read_document, write_document

INPUT_FOLDER = r"C:\Users\JeremyJoyner\OneDrive - IntegraCare\JJ\Other work\GlowAI\InputDocs"
OUTPUT_FOLDER = r"C:\Users\JeremyJoyner\OneDrive - IntegraCare\Code\Python\GlowAI\GlowAI_CoPilot_Assist\Python Output"

def main():
    for filename in os.listdir(INPUT_FOLDER):
        if filename.lower().endswith(".docx"):
            input_doc_path = os.path.join(INPUT_FOLDER, filename)
            print(f"Trying to open: {input_doc_path}")  # <-- Add this line
            document = read_document(input_doc_path)

            # Extract violations
            extractor = ViolationExtractor(input_doc_path)
            extractor.extract_violations()
            violations = extractor.get_violations()

            # Update Responsible Party titles (if needed)
            # (Assuming you want to update the original document as well)
            update_responsible_party_titles(document)

            # Format the document
            formatter = DocumentFormatter(violations)
            formatted_document = formatter.format_document()

            # Update Responsible Party titles in the output document
            update_responsible_party_titles(formatted_document)

            # Save output
            output_doc_path = os.path.join(
                OUTPUT_FOLDER, f"{os.path.splitext(filename)[0]}_processed.docx"
            )
            write_document(formatted_document, output_doc_path)
            print(f"Processed document saved to: {output_doc_path}")

if __name__ == "__main__":
    main()