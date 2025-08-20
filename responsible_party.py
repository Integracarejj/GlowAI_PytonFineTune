from docx import Document

# Mapping dictionary for Responsible Party replacements specific to IntegraCare
RESPONSIBLE_MAPPING = {
    "Director of Nursing": "IntegraCare Executive Operations Officer",
    "Nursing Supervisor": "IntegraCare Executive Operations Officer",
    "Nursing Director": "IntegraCare Executive Operations Officer",
    "Facility Manager": "IntegraCare Executive Operations Officer/Designee",
    "Training Coordinator": "IntegraCare Executive Operations Officer",
    "Quality Assurance Committee": "IntegraCare Executive Operations Officer/Designee",
    "Policy Review Team": "IntegraCare Policy Review Team",
    "Nursing Manager": "IntegraCare Executive Operations Officer",
    "Facility Administrator": "IntegraCare Executive Operations Officer/Designee",
}

def update_responsible_party_titles(doc):
    for para in doc.paragraphs:
        for old_title, new_title in RESPONSIBLE_MAPPING.items():
            if old_title in para.text:
                if "Responsible Party:" in para.text:
                    prefix = "Responsible Party: "
                    para.text = prefix + new_title
                    for run in para.runs:
                        run.bold = None
                    para.runs[0].bold = True  # keep prefix bold
                else:
                    para.text = para.text.replace(old_title, new_title)