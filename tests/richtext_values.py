from docxtpl import RichText, RichTextParagraph

for rich_text in (RichText, RichTextParagraph):
    for value in (0, 0.0, False):
        assert str(rich_text(value)) == str(rich_text(str(value)))
    for empty in (None, "", b""):
        assert str(rich_text(empty)) == ""
