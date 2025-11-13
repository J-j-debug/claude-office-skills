import json
import os
import shutil
import subprocess
import sys

# Add the project root to the Python path.
sys.path.append(os.path.abspath(os.path.dirname(__file__)))

from public.docx.scripts.document import Document

def update_document():
    """
    Updates a .docx template with data from a JSON file.
    """
    # 1. Read data from JSON file
    with open('data.json', 'r') as f:
        data = json.load(f)

    # 2. Unpack the template document
    if os.path.exists('unpacked'):
        shutil.rmtree('unpacked')
    subprocess.run(['python', 'public/docx/ooxml/scripts/unpack.py', 'template.docx', 'unpacked'], check=True)

    # 3. Load the unpacked document
    doc = Document('unpacked')

    # 4. Replace placeholders
    date_node = doc["word/document.xml"].get_node(tag="w:r", contains="{{DATE}}")
    if date_node:
        doc["word/document.xml"].replace_node(date_node, f'<w:r><w:t>{data["DATE"]}</w:t></w:r>')

    summary_node = doc["word/document.xml"].get_node(tag="w:r", contains="{{SUMMARY}}")
    if summary_node:
        doc["word/document.xml"].replace_node(summary_node, f'<w:r><w:t>{data["SUMMARY"]}</w:t></w:r>')

    # 5. Save the changes
    doc.save()

    # 6. Pack the document
    subprocess.run(['python', 'public/docx/ooxml/scripts/pack.py', 'unpacked', 'report.docx'], check=True)

    print("Created report.docx")

if __name__ == "__main__":
    update_document()
