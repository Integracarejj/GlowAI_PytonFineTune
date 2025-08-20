from docx import Document
import re

class ViolationExtractor:
    def __init__(self, input_path):
        self.input_path = input_path
        self.violations = []

    def extract_violations(self):
        doc = Document(self.input_path)
        current_violation = None

        for para in doc.paragraphs:
            text = para.text.strip()
            if self.is_violation_heading(text):
                if current_violation:
                    self.violations.append(current_violation)
                current_violation = {"heading": text, "content": []}
            elif current_violation:
                if text:  # skip blank lines
                    current_violation["content"].append(text)

        if current_violation:
            self.violations.append(current_violation)

    def is_violation_heading(self, text):
        # Matches lines like "1. Violation of 2600.187.d"
        return re.match(r"^\d+\.\s+Violation", text)

    def get_violations(self):
        return self.violations