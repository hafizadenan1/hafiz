"""Convert the research document to Word: Times New Roman, styled tables, embedded charts."""
import subprocess
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
N="Amrize_Research_Document_2026-12-25"
subprocess.run(["pandoc",N+".md","-o",N+".docx"],check=True)
d=Document(N+".docx"); F="Times New Roman"
def font(rpr):
    e=rpr.find(qn("w:rFonts"))
    if e is None: e=OxmlElement("w:rFonts"); rpr.insert(0,e)
    for k in list(e.attrib): del e.attrib[k]
    for k in ("ascii","hAnsi","cs","eastAsia"): e.set(qn("w:"+k),F)
for s in d.styles:
    if s.type in (1,2): font(s.element.get_or_add_rPr())
ST={s.name.lower():s for s in d.styles}
for n,z in (("Heading 1",18),("Heading 2",13.5),("Title",24),("Normal",11),("Body Text",11),("First Paragraph",11),("Compact",11)):
    if n.lower() in ST:
        s=ST[n.lower()]; s.font.size=Pt(z)
        if n[0] in "HT": s.font.color.rgb=RGBColor(0x1b,0x3a,0x5c); s.font.bold=True
        if n.startswith("Heading"): s.paragraph_format.keep_with_next=True; s.paragraph_format.space_before=Pt(14 if n[-1]=="1" else 10)
for s in d.sections: s.left_margin=s.right_margin=Cm(2.2); s.top_margin=s.bottom_margin=Cm(2)
def shade(c,col):
    p=c._tc.get_or_add_tcPr(); e=OxmlElement("w:shd"); e.set(qn("w:val"),"clear"); e.set(qn("w:fill"),col); p.append(e)
for t in d.tables:
    pr=t._tbl.tblPr; b=OxmlElement("w:tblBorders")
    for k in ("top","bottom","insideH"):
        e=OxmlElement("w:"+k); e.set(qn("w:val"),"single"); e.set(qn("w:sz"),"4"); e.set(qn("w:color"),"BFC7D1"); b.append(e)
    pr.append(b)
    W=[max(min(max(len(c.text) for c in col.cells),70),9)**.75 for col in t.columns]; tot=sum(W); t.autofit=False
    for col,w in zip(t.columns,W):
        col.width=Cm(17*w/tot)
        for c in col.cells: c.width=Cm(17*w/tot)
    for i,r in enumerate(t.rows):
        p=r._tr.get_or_add_trPr(); e=OxmlElement("w:cantSplit"); p.append(e)
        for c in r.cells:
            if i==0: shade(c,"E6ECF3")
            for q in c.paragraphs:
                q.paragraph_format.space_before=q.paragraph_format.space_after=Pt(2)
                if i<len(t.rows)-1: q.paragraph_format.keep_with_next=len(t.rows)<9
                for u in q.runs: u.font.size=Pt(9.5); u.bold=True if i==0 else u.bold
for q in d.paragraphs:
    if q._p.findall(".//"+qn("w:drawing")): q.paragraph_format.keep_with_next=True
    if q.text.startswith("3. Products"): q.paragraph_format.page_break_before=True
d.save(N+".docx")
