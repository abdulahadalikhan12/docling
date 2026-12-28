from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from docling.document_converter import DocumentConverter


def add_field(paragraph, instruction, settings):
    for content in (
        f'<w:fldChar w:fldCharType="begin"><w:ffData>{settings}</w:ffData></w:fldChar>',
        f"<w:instrText>{instruction}</w:instrText>",
        '<w:fldChar w:fldCharType="separate"/>',
        '<w:fldChar w:fldCharType="end"/>',
    ):
        paragraph._p.append(parse_xml(f"<w:r {nsdecls('w')}>{content}</w:r>"))


document = Document()
p = document.add_paragraph("Smoker: ")
add_field(p, "FORMCHECKBOX", '<w:checkBox><w:default w:val="0"/><w:checked/></w:checkBox>')
p.add_run(" yes ")
add_field(p, "FORMCHECKBOX", '<w:checkBox><w:default w:val="0"/></w:checkBox>')
p.add_run(" no")
p = document.add_paragraph("Country: ")
add_field(
    p,
    "FORMDROPDOWN",
    '<w:ddList><w:result w:val="1"/><w:listEntry w:val="Kenya"/>'
    '<w:listEntry w:val="Pakistan"/></w:ddList>',
)
document.save("form.docx")

print(DocumentConverter().convert("form.docx").document.export_to_markdown())
