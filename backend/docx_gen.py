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
    # Cover — premium banner design
    for _ in range(3): doc.add_paragraph()
    banner=doc.add_table(rows=1,cols=1); banner.alignment=WD_TABLE_ALIGNMENT.CENTER
    cell=banner.rows[0].cells[0]; shade(cell,tpl["heading_color"])
    cell.text=""
    bp=cell.paragraphs[0]; bp.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=bp.add_run("  OFFICE STUDIO  "); r.font.size=Pt(11); r.bold=True
    r.font.color.rgb=RGBColor.from_string("FFFFFF"); r.font.name=tpl["font"]
    bp.paragraph_format.space_before=Pt(10); bp.paragraph_format.space_after=Pt(10)
    for _ in range(2): doc.add_paragraph()
    t=doc.add_paragraph(); t.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=t.add_run(project["name"]); r.bold=True; r.font.size=Pt(34)
    r.font.color.rgb=RGBColor.from_string(tpl["heading_color"]); r.font.name=tpl["font"]
    bar=doc.add_table(rows=1,cols=1); bar.alignment=WD_TABLE_ALIGNMENT.CENTER
    bc=bar.rows[0].cells[0]; shade(bc,tpl["accent_color"]); bc.width=Cm(5)
    bc.text=""; bc.paragraphs[0].add_run(" ").font.size=Pt(2)
    s=doc.add_paragraph(); s.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=s.add_run("P R O D U C T   C A T A L O G U E"); r.font.size=Pt(15); r.bold=True
    r.font.color.rgb=RGBColor.from_string(tpl["accent_color"]); r.font.name=tpl["font"]
    for _ in range(3): doc.add_paragraph()
    info=doc.add_table(rows=1,cols=3); info.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,(big,small) in enumerate([(str(len(items)),"Products"),
            (str(len(set((it.get('category') or 'General') for it in items))),"Categories"),
            (db.now()[:4],"Edition")]):
        c=info.rows[0].cells[i]; shade(c,"EEF4FB"); c.text=""
        p1=c.paragraphs[0]; p1.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p1.add_run(big); r.bold=True; r.font.size=Pt(20)
        r.font.color.rgb=RGBColor.from_string(tpl["heading_color"])
        p2=c.add_paragraph(); p2.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p2.add_run(small); r.font.size=Pt(10); r.font.color.rgb=RGBColor.from_string("5B7186")
    d=doc.add_paragraph(); d.alignment=WD_ALIGN_PARAGRAPH.CENTER
    d.add_run(f"Generated {db.now()[:10]}  •  Office Studio").font.size=Pt(10)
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
    # Standard catalogue format: groupwise table, SL + item name/spec + picture beside
    from itertools import groupby
    sl=0
    for group,gitems in groupby(items,key=lambda it: it.get("category") or "General"):
        gitems=list(gitems)
        doc.add_heading(f"Group: {group}",level=1)
        tbl=doc.add_table(rows=1,cols=5); tbl.style='Table Grid'; tbl.alignment=WD_TABLE_ALIGNMENT.CENTER
        widths=[Cm(1.3),Cm(5.5),Cm(1.8),Cm(4.7),Cm(3.7)]
        for i,h in enumerate(["SL No","Item Name","Unit","Specification","Picture"]):
            set_cell(tbl.rows[0].cells[i],h,bold=True,color="FFFFFF",font=tpl["font"])
            shade(tbl.rows[0].cells[i],tpl["accent_color"]); tbl.rows[0].cells[i].width=widths[i]
        for it in gitems:
            sl+=1; cells=tbl.add_row().cells
            for i,w in enumerate(widths): cells[i].width=w
            set_cell(cells[0],sl,font=tpl["font"])
            cells[1].text=""; p=cells[1].paragraphs[0]
            r=p.add_run(it["name"]); r.bold=True; r.font.size=Pt(11); r.font.name=tpl["font"]
            meta=[(k,it.get(f)) for k,f in [("Brand","brand"),("Model","model"),
                  ("Manufacturer","manufacturer"),("Origin","origin")] if it.get(f)]
            set_cell(cells[2],it.get("unit") or "—",font=tpl["font"])
            cells[3].text=""
            for k,v in meta:
                p=cells[3].add_paragraph(); r=p.add_run(f"{k}: "); r.bold=True; r.font.size=Pt(9)
                r2=p.add_run(str(v)); r2.font.size=Pt(9)
            specs=db.jload(it.get("specs"),[]) if isinstance(it.get("specs"),str) else (it.get("specs") or [])
            for sp in specs:
                p=cells[3].add_paragraph(style='List Bullet')
                r=p.add_run(f"{sp.get('key','')}: "); r.bold=True; r.font.size=Pt(9)
                r2=p.add_run(str(sp.get("value",""))); r2.font.size=Pt(9)
            if it.get("description"):
                p=cells[3].add_paragraph(); r=p.add_run(it["description"]); r.font.size=Pt(9)
            img_path=None
            if it.get("image_id"):
                rec=db.row("SELECT * FROM product_images WHERE id=?",(it["image_id"],))
                if rec and os.path.exists(rec["stored_path"]): img_path=rec["stored_path"]
            cells[4].text=""
            if img_path:
                pp=cells[4].paragraphs[0]; pp.alignment=WD_ALIGN_PARAGRAPH.CENTER
                try: pp.add_run().add_picture(img_path,width=Cm(3.6))
                except Exception: pass
            else:
                set_cell(cells[4],"—",font=tpl["font"])
            if not cells[3].text.strip(): set_cell(cells[3],"—",font=tpl["font"])
            if sl%2==0:
                for c in cells: shade(c,"F7FAFE")
        doc.add_paragraph()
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
