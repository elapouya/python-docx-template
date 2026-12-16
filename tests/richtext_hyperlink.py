from io import BytesIO

from docx import Document
from docxtpl import DocxTemplate, RichText

template = BytesIO()
doc = Document()
doc.add_paragraph("{{r link }}", style="Heading 1")
doc.save(template)

tpl = DocxTemplate(template)
url = "https://example.org"
link = RichText("First\aSecond", bold=True, url_id=tpl.build_url_id(url))
tpl.render({"link": link})
output = BytesIO()
tpl.save(output)

first, second = Document(output).paragraphs
for paragraph, text in [(first, "First"), (second, "Second")]:
    assert paragraph.style.name == "Heading 1"
    (hyperlink,) = paragraph._p.xpath("./w:hyperlink")
    assert hyperlink.xpath("./w:r/w:t/text()") == [text]
    assert hyperlink.xpath("./w:r/w:rPr/w:b")
    rid = hyperlink.xpath("./@r:id")[0]
    assert paragraph.part.rels[rid].target_ref == url
