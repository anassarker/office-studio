import os, json
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import db

TEMPLATES={
 "classic":{"name":"Classic Professional","font":"Calibri","heading_color":"1F4E79","accent_color":"2E75B6","layout":"image-left","body_size":11,"margin_cm":2.0,"orientation":"portrait"},
 "modern":{"name":"Modern Card","font":"Calibri","heading_color":"0F5132","accent_color":"198754","layout":"image-top","body_size":11,"margin_cm":1.8,"orientation":"portrait"},
 "compact":{"name":"Compact List (multiple per page)","font":"Calibri","heading_color":"333333","accent_color":"666666","layout":"compact","body_size":10,"margin_cm":1.5,"orientation":"portrait"},
}
def shade(cell,color):
    tcPr=cell._tc.get_or_add_tcPr(); sh=OxmlElement('w:shd')
    sh.set(qn('w:fill'),color); sh.set(qn('w:val'),'clear'); tcPr.append(sh)
def set_cell(cell,text,bold=False,color=None,size=10,font="Calibri"):
    cell.text=""; p=cell.paragraphs[0]; r=p.add_run(str(text))
    r.bold=bold; r.font.size=Pt(size); r.font.name=font
    if color: r.font.color.rgb=RGBColor.from_string(color)
    p.paragraph_format.space_after=Pt(2); p.paragraph_format.space_before=Pt(2)
def add_page_number(paragraph):
    paragraph.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=paragraph.add_run("Page ")
    fld=OxmlElement('w:fldSimple'); fld.set(qn('w:instr'),' PAGE ')
    paragraph._p.append(fld)
    r2=paragraph.add_run(" of ")
    fld2=OxmlElement('w:fldSimple'); fld2.set(qn('w:instr'),' NUMPAGES ')
    paragraph._p.append(fld2)

def generate(project, items, profile, out_path):
    tpl=dict(TEMPLATES.get(project.get("template") or "classic", TEMPLATES["classic"]))
    if profile: tpl.update({k:v for k,v in profile.items() if v not in (None,"")})
    doc=Document()
    sec=doc.sections[0]
    if tpl.get("orientation")=="landscape":
        sec.orientation=WD_ORIENT.LANDSCAPE
        sec.page_width,sec.page_height=Cm(29.7),Cm(21.0)
    else:
        sec.page_width,sec.page_height=Cm(float(tpl.get("page_width_cm",21.0))),Cm(float(tpl.get("page_height_cm",29.7)))
    m=Cm(float(tpl.get("margin_cm",2.0)))
    sec.top_margin=sec.bottom_margin=sec.left_margin=sec.right_margin=m
    style=doc.styles['Normal']; style.font.name=tpl["font"]; style.font.size=Pt(float(tpl.get("body_size",11)))
    style.paragraph_format.space_after=Pt(6); style.paragraph_format.line_spacing=1.07
    for i,sz in [(1,20),(2,15),(3,12)]:
        hs=doc.styles[f'Heading {i}']; hs.font.name=tpl["font"]; hs.font.size=Pt(sz)
        hs.font.color.rgb=RGBColor.from_string(tpl["heading_color"]); hs.font.bold=True
    # header/footer
    hp=sec.header.paragraphs[0]; hp.text=project["name"]; hp.alignment=WD_ALIGN_PARAGRAPH.RIGHT
    for r in hp.runs: r.font.size=Pt(9); r.font.color.rgb=RGBColor.from_string("808080")
    add_page_number(sec.footer.paragraphs[0])
    # Cover
    for _ in range(6): doc.add_paragraph()
    t=doc.add_paragraph(); t.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=t.add_run(project["name"]); r.bold=True; r.font.size=Pt(30); r.font.color.rgb=RGBColor.from_string(tpl["heading_color"]); r.font.name=tpl["font"]
    s=doc.add_paragraph(); s.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=s.add_run("Product Catalogue"); r.font.size=Pt(16); r.font.color.rgb=RGBColor.from_string(tpl["accent_color"])
    d=doc.add_paragraph(); d.alignment=WD_ALIGN_PARAGRAPH.CENTER
    d.add_run(f"{len(items)} products  •  {db.now()[:10]}").font.size=Pt(11)
    doc.add_page_break()
    # Index
    doc.add_heading("Contents",level=1)
    tbl=doc.add_table(rows=1,cols=3); tbl.style='Table Grid'; tbl.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,h in enumerate(["#","Product","Category"]):
        set_cell(tbl.rows[0].cells[i],h,bold=True,color="FFFFFF",font=tpl["font"]); shade(tbl.rows[0].cells[i],tpl["accent_color"])
    for idx,it in enumerate(items,1):
        cells=tbl.add_row().cells
        set_cell(cells[0],idx,font=tpl["font"]); set_cell(cells[1],it["name"],font=tpl["font"]); set_cell(cells[2],it.get("category") or "—",font=tpl["font"])
    if tpl.get("layout")!="compact": doc.add_page_break()
    # Products
    for idx,it in enumerate(items):
        if idx>0 and tpl.get("layout")!="compact": doc.add_page_break()
        doc.add_heading(f"{idx+1}. {it['name']}",level=2)
        meta=[(k,it.get(f)) for k,f in [("Category","category"),("Brand","brand"),("Model","model"),
              ("Manufacturer","manufacturer"),("Country of Origin","origin"),("Quantity","quantity"),("Unit","unit")] if it.get(f)]
        img_path=None
        if it.get("image_id"):
            rec=db.row("SELECT * FROM product_images WHERE id=?",(it["image_id"],))
            if rec and os.path.exists(rec["stored_path"]): img_path=rec["stored_path"]
        desc=it.get("description") or "Description to be added — pending review."
        if tpl.get("layout")=="image-left" and img_path:
            t2=doc.add_table(rows=1,cols=2); t2.autofit=True
            c0,c1=t2.rows[0].cells; c0.width=Cm(6.5); c1.width=Cm(10)
            try: c0.paragraphs[0].add_run().add_picture(img_path,width=Cm(6))
            except Exception: pass
            c1.text=""; p=c1.paragraphs[0]; p.add_run(desc).font.size=Pt(float(tpl.get("body_size",11)))
            for k,v in meta:
                p=c1.add_paragraph(); r=p.add_run(f"{k}: "); r.bold=True; p.add_run(str(v))
        else:
            if img_path:
                p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
                try: p.add_run().add_picture(img_path,width=Cm(9 if tpl.get("layout")!="compact" else 5))
                except Exception: pass
            doc.add_paragraph(desc)
            if meta:
                p=doc.add_paragraph()
                for k,v in meta:
                    r=p.add_run(f"{k}: "); r.bold=True; p.add_run(f"{v}   ")
        specs=db.jload(it.get("specs"),[]) if isinstance(it.get("specs"),str) else (it.get("specs") or [])
        if specs:
            doc.add_heading("Technical Specifications",level=3)
            st=doc.add_table(rows=1,cols=2); st.style='Table Grid'
            set_cell(st.rows[0].cells[0],"Specification",bold=True,color="FFFFFF",font=tpl["font"]); shade(st.rows[0].cells[0],tpl["accent_color"])
            set_cell(st.rows[0].cells[1],"Details",bold=True,color="FFFFFF",font=tpl["font"]); shade(st.rows[0].cells[1],tpl["accent_color"])
            for sp in specs:
                cells=st.add_row().cells
                set_cell(cells[0],sp.get("key",""),bold=True,font=tpl["font"])
                set_cell(cells[1],sp.get("value",""),font=tpl["font"])
        else:
            p=doc.add_paragraph(); r=p.add_run("Technical specifications: to be confirmed (not fabricated).")
            r.italic=True; r.font.color.rgb=RGBColor.from_string("B45309")
    doc.core_properties.title=project["name"]
    doc.core_properties.author="AI Catalogue Maker"
    doc.save(out_path)
    return qa(out_path, items)

def qa(path, items):
    doc=Document(path)
    text="\n".join(p.text for p in doc.paragraphs)
    missing=[it["name"] for it in items if it["name"] not in text and
             not any(it["name"] in c.text for t in doc.tables for r in t.rows for c in r.cells)]
    images=sum(1 for rel in doc.part.rels.values() if "image" in rel.reltype)
    return {"valid_docx":True,"paragraphs":len(doc.paragraphs),"tables":len(doc.tables),
            "images_embedded":images,"products_expected":len(items),
            "missing_products":missing,"file_size":os.path.getsize(path),
            "blank_paragraph_ratio":round(sum(1 for p in doc.paragraphs if not p.text.strip())/max(1,len(doc.paragraphs)),2)}
