# -*- coding: utf-8 -*-
"""
Created : 2024-09-23

@author: Bart Broere
"""

from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docxtpl import DocxTemplate

DEST_FILE = "output/footnotes.docx"

tpl = DocxTemplate("templates/footnotes_tpl.docx")

context = {"a_jinja_variable": "A Jinja variable!"}

tpl.render(context)
tpl.save(DEST_FILE)

# Footnotes are shared across sections. The replacement is literal data,
# even if it happens to contain another template expression.
document = Document("templates/footnotes_tpl.docx")
document.add_section()
source = BytesIO()
document.save(source)
tpl = DocxTemplate(source)
tpl.render({"a_jinja_variable": "{{ untouched }}", "untouched": "rendered twice"})
output = BytesIO()
tpl.save(output)
with ZipFile(output) as package:
    footnotes = package.read("word/footnotes.xml")
    assert b"{{ untouched }}" in footnotes
    assert b"rendered twice" not in footnotes
