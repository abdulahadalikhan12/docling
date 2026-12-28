import re, subprocess
from pathlib import Path
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docling.document_converter import DocumentConverter
import docling
print("docling from", docling.__path__)
out = Path("/tmp/probe"); out.mkdir(exist_ok=True)
def field(p, ins, st):
    for c in ('<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="F"/><w:enabled/><w:calcOnExit w:val="0"/>%s</w:ffData></w:fldChar>' % st,
              '<w:instrText xml:space="preserve"> %s </w:instrText>' % ins, '<w:fldChar w:fldCharType="separate"/>', '<w:fldChar w:fldCharType="end"/>'):
        p._p.append(parse_xml("<w:r %s>%s</w:r>" % (nsdecls("w"), c)))
d = Document()
p = d.add_paragraph("Smoker: "); field(p, "FORMCHECKBOX", '<w:checkBox><w:sizeAuto/><w:default w:val="0"/><w:checked/></w:checkBox>'); p.add_run(" yes "); field(p, "FORMCHECKBOX", '<w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox>'); p.add_run(" no")
p = d.add_paragraph("Country: "); field(p, "FORMDROPDOWN", '<w:ddList><w:result w:val="2"/><w:listEntry w:val="Brazil"/><w:listEntry w:val="Kenya"/><w:listEntry w:val="Pakistan"/></w:ddList>'); p.add_run(" (choose one)")
d.save(out / "form.docx")
conv = DocumentConverter()
def show(f):
    print("=====", f.name); print(re.sub(r" {2,}", " ", conv.convert(f).document.export_to_markdown())[:6000])
show(out / "form.docx")
for ext in ("doc", "docx"):
    t = out / ("lo_" + ext); t.mkdir(exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", ext, "--outdir", str(t), str(out / "form.docx")], check=True, timeout=120)
    if ext == "docx":
        import zipfile
        x = zipfile.ZipFile(t / "form.docx").read("word/document.xml").decode()
        print("LO XML:", x[x.find("<w:body>"):][:3500])
    show(t / ("form." + ext))
for n in ("checkboxes", "form_footnotes"):
    f = Path("/tmp/poi/test-data/document") / (n + ".docx")
    md = conv.convert(f).document.export_to_markdown()
    print("=====", n, "symbols:", sum(md.count(c) for c in "\u2610\u2612"))
    cells = dict.fromkeys(re.sub(r"\s+", " ", c).strip() for c in md.replace("\n", "|").split("|"))
    print("\n".join(c[:300] for c in cells if re.search("[\u2610\u2612]|Sex|Brazil\\?|check|Or |Sequence", c)))
