# -*- coding: utf-8 -*-
"""
Created : 2024-09-23

@author: Bart Broere
"""

from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from jinja2 import Environment, StrictUndefined
from lxml import etree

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

# Use the endnotes part already present in the Word fixture.
endnotes_part = document.part.part_related_by(RT.ENDNOTES)
notes = etree.fromstring(endnotes_part.blob)
note = etree.SubElement(notes, "{%s}endnote" % notes.nsmap["w"])
note.set("{%s}id" % notes.nsmap["w"], "1")
paragraph = etree.SubElement(note, "{%s}p" % notes.nsmap["w"])
for fragment in ("{{ end", "note | upper }}"):
    run = etree.SubElement(paragraph, "{%s}r" % notes.nsmap["w"])
    etree.SubElement(run, "{%s}t" % notes.nsmap["w"]).text = fragment
endnotes_part._blob = etree.tostring(notes, encoding="utf-8")
source = BytesIO()
document.save(source)
tpl = DocxTemplate(source)
context = {"a_jinja_variable": "first", "endnote": "Second & final"}
env = Environment(autoescape=True, undefined=StrictUndefined)
tpl.render(context, jinja_env=env)
output = BytesIO()
tpl.save(output)
with ZipFile(output) as package:
    notes = etree.fromstring(package.read("word/endnotes.xml"))
    assert "SECOND & FINAL" in "".join(notes.itertext())
    assert b"first" in package.read("word/footnotes.xml")

# Discovery runs on the original template even after a successful render.
assert "endnote" in tpl.get_undeclared_template_variables(jinja_env=env)
assert tpl.get_undeclared_template_variables(
    jinja_env=env, context={"a_jinja_variable": "first"}
) == {"endnote"}
assert tpl.get_undeclared_template_variables(jinja_env=env, context=context) == set()
