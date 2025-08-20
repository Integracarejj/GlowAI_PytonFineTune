from docx import Document
import re

SECTION_HEADING_MAPPING = {
    "Ongoing Staff Education": "Education",
    "Staff Education and Training": "Education",
    "Implement Immediate Staff Training": "Education",
    "Staff Training on Documentation Procedures": "Education",
    "Short Term Actions": "Immediate Corrective Action",
    "Immediate Cessation of Prohibited Drug Use": "Immediate Corrective Action",
    "Rectify Missing Notation": "Immediate Corrective Action",
    "Conduct Comprehensive Reassessment": "Immediate Corrective Action",
    "Corrective Staff Training": "Immediate Corrective Action",
    "Long Term Actions": "Long Term Actions",
    "Strengthen Monitoring and Audit Systems": "Long Term Actions",
    "Strengthen Communication with Healthcare Providers": "Long Term Actions",
    "Regular Audit of Assessment Compliance": "Long Term Actions",
    "Implement a Documentation Audit System": "Long Term Actions",
    # Add more as needed
}

SKIP_HEADINGS = {"Short Term Actions", "Long Term Actions"}

BOLD_PHRASES = [
    "Code Definition",
    "Details",
    "Action Plan",
    "Steps",
    "Responsible Party",
    "Time line"
]

UNWANTED_BLOCKS = [
    "Implement Immediate Quality Controls",
    "Review and Update Documentation Processes",
    "Policy Review and Update",
    "Regular Quality Assurance Checks",
    "Update Current Assessment Process",
    "Policy Update and Communication",
    "Establish a Continuous Education Program"
]

def map_section_heading(line):
    clean_line = re.sub(r"^\d+(\.\d+)?\.?\s*", "", line).strip()
    for old, new in SECTION_HEADING_MAPPING.items():
        if clean_line.lower().startswith(old.lower()) or old.lower() in clean_line.lower():
            return new
    return None

def is_bold_phrase(line):
    for phrase in BOLD_PHRASES:
        if line.strip().lower().startswith(phrase.lower()):
            return phrase
    return None

ALLOWED_H4 = {"Immediate Corrective Action", "Education", "Long Term Actions"}

class DocumentFormatter:
    def __init__(self, violations):
        self.violations = violations

    def format_document(self):
        doc = Document()
        disclaimer_found = False

        for violation in self.violations:
            # Skip everything until after "Disclaimer"
            if not disclaimer_found:
                for line in [violation['heading']] + violation.get('content', []):
                    if "disclaimer" in line.lower():
                        disclaimer_found = True
                        break
                if not disclaimer_found:
                    continue
                # Skip the disclaimer paragraph itself
                continue

            self.add_violation_section(doc, violation)

        remove_unbolded_steps(doc)  # <--- Add this line

        return doc

    def add_violation_section(self, doc, violation):
        doc.add_heading(violation['heading'], level=2)
        lines = [re.sub(r"^\d+(\.\d+)?\.?\s*", "", l).strip() for l in violation.get('content', [])]
        i = 0
        last_h4 = None
        skip_block = False
        seen_h4 = set()
        seen_steps = False  # Add this at the start of add_violation_section, just before the while loop

        while i < len(lines):
            clean_line = lines[i]

            # Unwanted block skipping logic (as before)
            if any(clean_line.lower().startswith(b.lower()) for b in UNWANTED_BLOCKS):
                skip_block = True
                last_h4 = None
                i += 1
                continue
            if skip_block and (
                map_section_heading(clean_line) in ALLOWED_H4
                or re.match(r"^\d+\.\s*Violation", clean_line)
                or clean_line in SECTION_HEADING_MAPPING
                or clean_line in ALLOWED_H4
            ):
                skip_block = False
            if skip_block:
                i += 1
                continue

            # Skip "Short Term Actions" and "Long Term Actions"
            if clean_line in SKIP_HEADINGS:
                i += 1
                continue

            # Section heading mapping and replacement
            mapped_heading = map_section_heading(clean_line)
            if mapped_heading:
                # If we've already seen this Heading 4, skip until next Heading 4 or violation
                if mapped_heading in ALLOWED_H4:
                    if mapped_heading in seen_h4:
                        # Skip all lines until next Heading 4 or violation
                        i += 1
                        while i < len(lines):
                            next_line = lines[i]
                            next_mapped = map_section_heading(next_line)
                            if next_mapped in ALLOWED_H4 or re.match(r"^\d+\.\s*Violation", next_line):
                                break
                            i += 1
                        continue
                    else:
                        doc.add_paragraph(mapped_heading, style="Heading 4")
                        last_h4 = mapped_heading
                        seen_steps = False  # Reset when you hit a new Heading 4
                        seen_h4.add(mapped_heading)
                else:
                    last_h4 = None
                i += 1
                continue

            # Violation Description as Heading 3, then output Code Definition and Details if present
            if clean_line.lower() == "violation description":
                doc.add_paragraph(clean_line, style="Heading 3")
                # Look ahead for Code Definition and Details
                for j in range(1, 3):  # Look at next two lines
                    if i + j < len(lines):
                        next_line = lines[i + j]
                        for phrase in ["Code Definition", "Details"]:
                            if next_line.lower().startswith(phrase.lower()):
                                para = doc.add_paragraph()
                                match = re.match(rf"({phrase})(:)?(.*)", next_line, re.IGNORECASE)
                                if match:
                                    label = match.group(1)
                                    colon = match.group(2) if match.group(2) else ""
                                    rest = match.group(3)
                                    run1 = para.add_run(label + colon)
                                    run1.bold = True
                                    run2 = para.add_run(rest)
                                else:
                                    run = para.add_run(next_line)
                                    run.bold = True
                i += 3  # Skip Violation Description, Code Definition, Details
                continue

            # Only allow sub-sections if they're under an allowed Heading 4
            if last_h4 is None and any(clean_line.lower().startswith(phrase.lower()) for phrase in BOLD_PHRASES):
                i += 1
                continue

            # Only bold the label for these phrases (e.g. "Action Plan:", "Responsible Party:")
            for phrase in BOLD_PHRASES:
                if clean_line.lower().startswith(phrase.lower()):
                    # --- START PATCH ---
                    if phrase.lower() == "steps":
                        if seen_steps:
                            i += 1
                            break  # Skip this "Steps:" label and move to next line
                        seen_steps = True
                        para = doc.add_paragraph()
                        match = re.match(rf"({phrase})(:)?(.*)", clean_line, re.IGNORECASE)
                        if match:
                            label = match.group(1)
                            colon = match.group(2) if match.group(2) else ""
                            rest = match.group(3)
                            run1 = para.add_run(label + colon)
                            run1.bold = True
                            run2 = para.add_run(rest)
                        else:
                            run = para.add_run(clean_line)
                            run.bold = True

                        i += 1
                        while i < len(lines):
                            next_line = lines[i].strip()
                            # Stop if next line is a bold phrase, heading, or empty
                            if (
                                not next_line
                                or any(next_line.lower().startswith(p.lower()) for p in BOLD_PHRASES)
                                or map_section_heading(next_line) in ALLOWED_H4
                                or re.match(r"^\d+\.\s*Violation", next_line)
                            ):
                                break
                            doc.add_paragraph(next_line, style="List Bullet")
                            i += 1
                        continue  # This skips the rest of the while loop for this iteration
                    # --- END PATCH ---
                    para = doc.add_paragraph()
                    match = re.match(rf"({phrase})(:)?(.*)", clean_line, re.IGNORECASE)
                    if match:
                        label = match.group(1)
                        colon = match.group(2) if match.group(2) else ""
                        rest = match.group(3)
                        run1 = para.add_run(label + colon)
                        run1.bold = True
                        run2 = para.add_run(rest)
                    else:
                        run = para.add_run(clean_line)
                        run.bold = True

                    # If this is a Steps: section, add bullets for following lines
                    if phrase.lower() == "steps":
                        i += 1
                        while i < len(lines):
                            next_line = lines[i].strip()
                            # Stop if next line is a bold phrase, heading, or empty
                            if (
                                not next_line
                                or any(next_line.lower().startswith(p.lower()) for p in BOLD_PHRASES)
                                or map_section_heading(next_line) in ALLOWED_H4
                                or re.match(r"^\d+\.\s*Violation", next_line)
                            ):
                                break
                            doc.add_paragraph(next_line, style="List Bullet")
                            i += 1
                        # If the next line is "Steps:" (possibly a stray label), skip it
                        if i < len(lines) and lines[i].strip().lower().startswith("steps"):
                            i += 1
                        continue  # This skips the rest of the while loop for this iteration
                    break
            else:
                # Remove numbering from section headings like "1.1 Action Plan"
                numbered_section = re.match(r"^\d+(\.\d+)?\s*(Action Plan|Steps|Responsible Party|Time line)", clean_line, re.IGNORECASE)
                if numbered_section:
                    section = numbered_section.group(2)
                    para = doc.add_paragraph()
                    run = para.add_run(section)
                    run.bold = True
                    i += 1
                    continue

                # Default: normal paragraph
                doc.add_paragraph(clean_line, style='Normal')
            i += 1

def remove_unbolded_steps(doc):
    for para in doc.paragraphs[:]:  # Copy the list to avoid issues while removing
        if para.text.strip() == "Steps:":
            if not any(run.bold for run in para.runs):
                p = para._element
                p.getparent().remove(p)