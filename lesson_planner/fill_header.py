from docx import Document
from lesson_data import lesson_data
from lesson_data import lesson_stages
from datetime import date, datetime
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

# Helper to insert a new paragraph immediately after a given paragraph
def insert_paragraph_after(paragraph, text=None, style=None):
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        new_para.add_run(text)
    if style:
        try:
            new_para.style = style
        except KeyError:
            pass
    return new_para


doc = Document("lesson_template.docx")

print("NUMBER OF TABLES:", len(doc.tables))
for i, table in enumerate(doc.tables):
    print("Table", i, "has", len(table.rows), "rows")



today = date.today().strftime("%d/%m/%Y")
current_time = datetime.now().strftime("%H:%M")

# Function to replace text in a paragraph
def replace_text(paragraph, placeholder, value):
    if placeholder in paragraph.text:
        paragraph.text = paragraph.text.replace(placeholder, value)

# Replace in normal paragraphs
#Replace name in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{teacher_name}", str(lesson_data.get("teacher_name", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{teacher_name}", str(lesson_data.get("teacher_name", "")))

#Replacing subject in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{subject}", str(lesson_data.get("subject", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{subject}", str(lesson_data.get("subject", "")))

# replacing grade as the place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{grade}", str(lesson_data.get("grade", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{grade}", str(lesson_data.get("grade", "")))

# replacing Strand as placeholder               
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{strand}", str(lesson_data.get("strand", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{strand}", str(lesson_data.get("strand", "")))

# replacing sub_strand as place holder               
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{sub_strand}", str(lesson_data.get("sub_strand", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{sub_strand}", str(lesson_data.get("sub_strand", "")))

# replacing date as place holder               
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{date}", today)

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{date}", today)

# replacing time as place holder               
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{time}", current_time)

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{time}", current_time)

#Replacing no_of_students in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{no_of_students}", str(lesson_data.get("no_of_students", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{no_of_students}", str(lesson_data.get("no_of_students", "")))

#Replacing school_name in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{school_name}", str(lesson_data.get("school_name", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{school_name}", str(lesson_data.get("school_name", "")))
                
#Replacing community in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{community}", str(lesson_data.get("community", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{community}", str(lesson_data.get("community", "")))

#Replacing assignment in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{assignment}", str(lesson_data.get("assignment", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{assignment}", str(lesson_data.get("assignment", "")))

#Replacing link in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{link}", str(lesson_data.get("link", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{link}", str(lesson_data.get("link", "")))

#Replacing evaluation in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{evaluation}", str(lesson_data.get("evaluation", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{evaluation}", str(lesson_data.get("evaluation", "")))

# Handle lesson objectives in normal paragraphs
for paragraph in doc.paragraphs:
    if "{lesson_objectives}" in paragraph.text:
        objectives = lesson_data.get("lesson_objectives", [])
        if not objectives:
            paragraph.text = ""
            continue

        # Replace placeholder paragraph with first objective
        paragraph.text = objectives[0]
        try:
            paragraph.style = "List Bullet"
        except KeyError:
            pass

        prev_para = paragraph
        for objective in objectives[1:]:
            prev_para = insert_paragraph_after(prev_para, objective, style="List Bullet")

# Handle lesson objectives inside tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                if "{lesson_objectives}" in paragraph.text:
                    objectives = lesson_data.get("lesson_objectives", [])
                    if not objectives:
                        paragraph.text = ""
                        continue

                    # Replace placeholder paragraph with first objective
                    paragraph.text = objectives[0]
                    try:
                        paragraph.style = "List Bullet"
                    except KeyError:
                        pass

                    prev_para = paragraph
                    for objective in objectives[1:]:
                        prev_para = insert_paragraph_after(prev_para, objective, style="List Bullet")

#Replacing key_inquiry_question in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{key_inquiry_question}", str(lesson_data.get("key_inquiry_question", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{key_inquiry_question}", str(lesson_data.get("key_inquiry_question", "")))
#Replacing values in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{values}", str(lesson_data.get("values", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{values}", str(lesson_data.get("values", "")))

#Replacing pcis in place holder
for paragraph in doc.paragraphs:
    replace_text(paragraph, "{pcis}", str(lesson_data.get("pcis", "")))

# Replace in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text(paragraph, "{pcis}", str(lesson_data.get("pcis", "")))
#Working on lesson stages
lesson_table = doc.tables[0]

# Keep header row, remove any existing data rows
while len(lesson_table.rows) > 1:
    lesson_table._tbl.remove(lesson_table.rows[1]._tr)

# Expected column order: time, stage, teacher_activity, learner_activity, assessment, resources
_expected_cols = 6
for stage in lesson_stages:
    row = lesson_table.add_row().cells
    if len(row) < _expected_cols:
        print(f"Warning: lesson table has {len(row)} columns; expected {_expected_cols}. Filling available columns.")

    # Fill available columns safely
    mapping = [
        (0, "time"),
        (1, "stage"),
        (2, "teacher_activity"),
        (3, "learner_activity"),
        (4, "assessment"),
        (5, "resources"),
    ]
    for idx, key in mapping:
        if idx < len(row):
            row[idx].paragraphs[0].text = stage.get(key, "")


# Save the new file

try:
    doc.save("lesson_filled.docx")
except PermissionError:
    import time
    fallback_name = f"lesson_filled_{int(time.time())}.docx"
    doc.save(fallback_name)
    print(f"Could not overwrite 'lesson_filled.docx' (maybe it's open). Saved to '{fallback_name}' instead.")


    
