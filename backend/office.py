"""Office Tools engine: shared conversion/processing handlers behind a tool registry."""
import os, re, csv, json, zipfile, hashlib, difflib, subprocess, shutil, io
from PIL import Image, ImageEnhance, ImageOps, ImageDraw, ImageFont
import db

OUT=os.path.join(db.STORAGE,"generated"); os.makedirs(OUT,exist_ok=True)
def outpath(name):
    base=re.sub(r"[^\w.\- ]","_",name); return os.path.join(OUT,f"{db.uid()}_{base}")
def stem(p): return os.path.splitext(os.path.basename(p))[0]
def ext(p): return os.path.splitext(p)[1].lower()

def libreoffice_convert(path, target_ext):
    exe=shutil.which("libreoffice") or shutil.which("soffice")
    if not exe: raise RuntimeError("LibreOffice not found. Install LibreOffice for high-fidelity Word/Excel/PowerPoint rendering, or use the built-in fallback tools.")
    tmp=os.path.join(OUT,"lo_"+db.uid()); os.makedirs(tmp)
    r=subprocess.run([exe,"--headless","--convert-to",target_ext,"--outdir",tmp,path],
                     capture_output=True,text=True,timeout=180)
    produced=[os.path.join(tmp,f) for f in os.listdir(tmp)]
    if not produced: raise RuntimeError(f"LibreOffice conversion failed: {r.stderr[-400:]}")
    dest=outpath(stem(path)+"."+target_ext); shutil.move(produced[0],dest); shutil.rmtree(tmp,ignore_errors=True)
    return dest

def pdf_doc(path,password=""):
    import fitz
    d=fitz.open(path)
    if d.needs_pass:
        if not password or not d.authenticate(password): raise RuntimeError("PDF is password protected — provide the correct password.")
    return d
def parse_pages(spec,total):
    if not spec: return list(range(total))
    pages=[]
    for part in str(spec).split(","):
        part=part.strip()
        if "-" in part:
            a,b=part.split("-",1); pages+=list(range(int(a)-1,int(b)))
        elif part: pages.append(int(part)-1)
    return [p for p in pages if 0<=p<total]

# ---------- PDF handlers ----------
def pdf_to_docx(files,o):
    from docx import Document
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); doc=Document()
        for i,page in enumerate(d):
            if i: doc.add_page_break()
            for block in page.get_text("blocks"):
                t=block[4].strip()
                if t: doc.add_paragraph(t)
            for img in page.get_images(full=True):
                try:
                    import fitz; pix=fitz.Pixmap(d,img[0])
                    if pix.n>4: pix=fitz.Pixmap(fitz.csRGB,pix)
                    doc.add_picture(io.BytesIO(pix.tobytes("png")))
                except Exception: pass
        p=outpath(stem(f)+".docx"); doc.save(p); outs.append(p)
    return outs,"Editable reconstruction: text + images extracted page by page. Complex layout/tables may need review.",None
def pdf_to_xlsx(files,o):
    import pdfplumber
    from openpyxl import Workbook
    outs=[]
    for f in files:
        wb=Workbook(); wb.remove(wb.active); found=0
        with pdfplumber.open(f,password=o.get("password") or None) as pdf:
            for i,page in enumerate(pdf.pages,1):
                tables=page.extract_tables() or []
                if tables:
                    for ti,t in enumerate(tables,1):
                        ws=wb.create_sheet(f"p{i}_table{ti}"[:31]); found+=1
                        for row in t: ws.append([c or "" for c in row])
                else:
                    ws=wb.create_sheet(f"page{i}"[:31])
                    for ln in (page.extract_text() or "").splitlines(): ws.append([ln])
        if not wb.sheetnames: wb.create_sheet("Sheet")
        p=outpath(stem(f)+".xlsx"); wb.save(p); outs.append(p)
    return outs,f"Extracted tables to sheets (text fallback where no table detected).",None
def pdf_to_pptx(files,o):
    from pptx import Presentation
    from pptx.util import Inches
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); prs=Presentation()
        prs.slide_width=Inches(13.33); prs.slide_height=Inches(7.5)
        for page in d:
            slide=prs.slides.add_slide(prs.slide_layouts[6])
            pix=page.get_pixmap(dpi=130)
            slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")),0,0,prs.slide_width,prs.slide_height)
            tb=slide.shapes.add_textbox(Inches(0.3),Inches(6.9),Inches(12),Inches(0.5))
            tb.text_frame.text=(page.get_text()[:300]).replace("\n"," ")
        p=outpath(stem(f)+".pptx"); prs.save(p); outs.append(p)
    return outs,"Visual reproduction: each slide is the rendered page image plus extracted text in a text box.",None
def pdf_to_images(fmt):
    def h(files,o):
        outs=[]
        for f in files:
            d=pdf_doc(f,o.get("password","")); dpi=int(o.get("dpi",180))
            for i in parse_pages(o.get("pages"),len(d)):
                pix=d[i].get_pixmap(dpi=dpi)
                p=outpath(f"{stem(f)}_page{i+1}.{fmt}"); pix.save(p); outs.append(p)
        return outs,f"Rendered at {o.get('dpi',180)} DPI.",None
    return h
def images_to_pdf(files,o):
    imgs=[]
    for f in files:
        im=Image.open(f).convert("RGB"); imgs.append(im)
    if not imgs: raise RuntimeError("No images supplied.")
    nm=o.get("name") or "images.pdf"; p=outpath(nm if nm.lower().endswith(".pdf") else nm+".pdf")
    imgs[0].save(p,save_all=True,append_images=imgs[1:],resolution=float(o.get("dpi",200)))
    return [p],f"{len(imgs)} image(s) combined in upload order.",None
def merge_pdfs(files,o):
    import fitz; out=fitz.open()
    for f in files:
        d=pdf_doc(f,o.get("password","")); out.insert_pdf(d)
    p=outpath(o.get("name") or "merged.pdf"); out.save(p)
    return [p],f"Merged {len(files)} PDFs, {len(out)} pages total.",None
def split_pdf(files,o):
    import fitz; outs=[]
    every=int(o.get("every",0) or 0)
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        if o.get("ranges"):
            groups=[parse_pages(r,len(d)) for r in str(o["ranges"]).split(";")]
        elif every:
            groups=[list(range(i,min(i+every,len(d)))) for i in range(0,len(d),every)]
        elif o.get("pages"):
            groups=[[p] for p in parse_pages(o["pages"],len(d))]
        else:
            groups=[[i] for i in range(len(d))]
        for gi,g in enumerate(groups,1):
            if not g: continue
            nd=fitz.open()
            for pi in g: nd.insert_pdf(d,from_page=pi,to_page=pi)
            p=outpath(f"{stem(f)}_part{gi}.pdf"); nd.save(p); outs.append(p)
    return outs,f"Created {len(outs)} PDF file(s).",None
def pdf_pages_op(kind):
    def h(files,o):
        import fitz; outs=[]
        for f in files:
            d=pdf_doc(f,o.get("password","")); total=len(d)
            sel=parse_pages(o.get("pages"),total)
            if kind=="extract":
                nd=fitz.open()
                for pi in sel: nd.insert_pdf(d,from_page=pi,to_page=pi)
                d=nd
            elif kind=="delete":
                for pi in sorted(sel,reverse=True): d.delete_page(pi)
            elif kind=="rotate":
                for pi in sel: d[pi].set_rotation((d[pi].rotation+int(o.get("degrees",90)))%360)
            elif kind=="reorder":
                order=parse_pages(o.get("order"),total)
                if sorted(order)!=list(range(total)): raise RuntimeError("Order must list every page exactly once, e.g. 3,1,2")
                d.select(order)
            p=outpath(f"{stem(f)}_{kind}.pdf"); d.save(p); outs.append(p)
        return outs,f"{kind.capitalize()} applied.",None
    return h
def compress_pdf(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for page in d:
            for img in page.get_images(full=True):
                try:
                    xref=img[0]; pix=d.extract_image(xref)
                    im=Image.open(io.BytesIO(pix["image"])).convert("RGB")
                    maxw=int(o.get("max_width",1400))
                    if im.width>maxw: im=im.resize((maxw,int(im.height*maxw/im.width)))
                    buf=io.BytesIO(); im.save(buf,"JPEG",quality=int(o.get("quality",65)))
                    d.replace_image(xref,stream=buf.getvalue())
                except Exception: pass
        p=outpath(stem(f)+"_compressed.pdf")
        d.save(p,garbage=4,deflate=True,clean=True); outs.append(p)
    return outs,"Images recompressed and unused objects removed. Check quality before replacing originals.",None
def protect_pdf(files,o):
    import fitz; outs=[]
    if not o.get("new_password"): raise RuntimeError("Set a new password in options.")
    for f in files:
        d=pdf_doc(f,o.get("password","")); p=outpath(stem(f)+"_protected.pdf")
        d.save(p,encryption=fitz.PDF_ENCRYPT_AES_256,owner_pw=o["new_password"],user_pw=o["new_password"])
        outs.append(p)
    return outs,"AES-256 password protection applied.",None
def unlock_pdf(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); p=outpath(stem(f)+"_unlocked.pdf"); d.save(p); outs.append(p)
    return outs,"Password removed (only possible with the correct password you supplied).",None
def pdf_stamp(kind):
    def h(files,o):
        import fitz; outs=[]
        for f in files:
            d=pdf_doc(f,o.get("password",""))
            for i,page in enumerate(d):
                if kind=="page_numbers":
                    page.insert_text((page.rect.width/2-20,page.rect.height-24),f"{i+1} / {len(d)}",fontsize=10,color=(0.3,0.3,0.3))
                elif kind=="watermark":
                    pt=fitz.Point(page.rect.width/4,page.rect.height/2)
                    page.insert_text(pt,o.get("text","CONFIDENTIAL"),
                                     fontsize=int(o.get("size",48)),color=(0.8,0.8,0.8),
                                     morph=(pt,fitz.Matrix(30)))
                elif kind=="add_text":
                    page.insert_text((float(o.get("x",72)),float(o.get("y",72))),o.get("text","Text"),
                                     fontsize=int(o.get("size",14)))
                elif kind=="add_image" and o.get("_image_path"):
                    page.insert_image(fitz.Rect(72,72,272,272),filename=o["_image_path"])
            p=outpath(f"{stem(f)}_{kind}.pdf"); d.save(p); outs.append(p)
        return outs,f"{kind.replace('_',' ').capitalize()} applied to every page.",None
    return h
def pdf_extract_images(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for i,page in enumerate(d):
            for j,img in enumerate(page.get_images(full=True)):
                try:
                    info=d.extract_image(img[0])
                    p=outpath(f"{stem(f)}_p{i+1}_img{j+1}.{info['ext']}")
                    open(p,"wb").write(info["image"]); outs.append(p)
                except Exception: pass
    return outs,f"Extracted {len(outs)} embedded image(s).",None
def pdf_text(files,o):
    outs=[]; alltext=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        t="\n\n".join(f"--- Page {i+1} ---\n{pg.get_text()}" for i,pg in enumerate(d))
        alltext.append(t); p=outpath(stem(f)+".txt"); open(p,"w",encoding="utf-8").write(t); outs.append(p)
    return outs,"Text extracted in reading order.", "\n".join(alltext)[:20000]
def pdf_search(files,o):
    q=o.get("query",""); hits=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for i,page in enumerate(d):
            n=len(page.search_for(q)) if q else 0
            if n: hits.append(f"{os.path.basename(f)} — page {i+1}: {n} match(es)")
    return [],f"{len(hits)} page(s) contain '{q}'.","\n".join(hits) or "No matches."
def pdf_metadata(files,o):
    outs=[]; info=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        if o.get("title") or o.get("author"):
            m=dict(d.metadata); 
            if o.get("title"): m["title"]=o["title"]
            if o.get("author"): m["author"]=o["author"]
            d.set_metadata(m); p=outpath(stem(f)+"_metadata.pdf"); d.save(p); outs.append(p)
        info.append(f"{os.path.basename(f)}: {len(d)} pages, {json.dumps(d.metadata)}")
    return outs,"Metadata shown" + (" and updated copy saved." if outs else "."),"\n".join(info)
def pdf_repair(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); p=outpath(stem(f)+"_repaired.pdf")
        d.save(p,garbage=4,deflate=True,clean=True); outs.append(p)
    return outs,"Rebuilt PDF structure (garbage-collected, cleaned). Severely damaged files may still fail.",None

# ---------- OCR ----------
_ocr=None
def ocr_image(path, lang="en"):
    global _ocr
    # Tesseract first (supports Bangla with ben data)
    try:
        import pytesseract
        code={"en":"eng","bn":"ben","en+bn":"eng+ben"}.get(lang,"eng")
        data=pytesseract.image_to_data(Image.open(path),lang=code,output_type=pytesseract.Output.DATAFRAME)
        words=[(str(r.text),float(r.conf)) for r in data.itertuples() if str(r.text).strip() and float(r.conf)>=0]
        text=pytesseract.image_to_string(Image.open(path),lang=code)
        conf=round(sum(c for _,c in words)/max(1,len(words)),1)
        return text,conf,"tesseract"
    except Exception:
        pass
    try:
        if _ocr is None:
            from rapidocr_onnxruntime import RapidOCR; _ocr=RapidOCR()
        result,_=_ocr(path)
        if not result: return "",0,"rapidocr"
        lines=sorted(result,key=lambda r:(r[0][0][1],r[0][0][0]))
        text="\n".join(r[1] for r in lines)
        conf=round(sum(float(r[2]) for r in lines)/len(lines)*100,1)
        note="rapidocr (English/Latin; install Tesseract with 'ben' data for Bangla OCR)"
        return text,conf,note
    except Exception as e:
        raise RuntimeError(f"OCR engine unavailable ({e}). Install Tesseract OCR (with ben language for Bangla) and pytesseract.")
def ocr_files(files,o):
    outs=[]; texts=[]
    for f in files:
        if ext(f)==".pdf":
            d=pdf_doc(f,o.get("password","")); page_texts=[]; confs=[]
            for i,page in enumerate(d):
                if page.get_text().strip() and not o.get("force"):
                    page_texts.append(page.get_text()); continue
                pix=page.get_pixmap(dpi=250); tmp=outpath(f"ocr_tmp_{i}.png"); pix.save(tmp)
                t,c,eng=ocr_image(tmp,o.get("lang","en")); page_texts.append(t); confs.append(c); os.remove(tmp)
            text="\n\n".join(page_texts)
            msg=f"OCR confidence avg {round(sum(confs)/max(1,len(confs)),1)}% on scanned pages."
        else:
            text,conf,eng=ocr_image(f,o.get("lang","en"))
            msg=f"OCR engine: {eng}; average confidence {conf}%. Review highlighted/uncertain text before use."
        texts.append(text); p=outpath(stem(f)+"_ocr.txt"); open(p,"w",encoding="utf-8").write(text); outs.append(p)
    return outs,msg,"\n\n".join(texts)[:20000]
def ocr_to_docx(files,o):
    from docx import Document
    outs,msg,text=ocr_files(files,o); docs=[]
    for f in files:
        pass
    doc=Document()
    for para in (text or "").split("\n"):
        if para.strip(): doc.add_paragraph(para)
    p=outpath("ocr_document.docx"); doc.save(p)
    return [p],msg+" Editable Word created from OCR text.",text
def ocr_table_xlsx(files,o):
    from openpyxl import Workbook
    outs,msg,text=ocr_files(files,o); wb=Workbook(); ws=wb.active; ws.title="OCR Table"
    for ln in (text or "").splitlines():
        cells=re.split(r"\s{2,}|\t|\|",ln.strip())
        if any(cells): ws.append(cells)
    p=outpath("ocr_table.xlsx"); wb.save(p)
    return [p],msg+" Rows split into columns by spacing — verify alignment.",text
def searchable_pdf(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for page in d:
            if page.get_text().strip(): continue
            pix=page.get_pixmap(dpi=250); tmp=outpath("ocr_tmp.png"); pix.save(tmp)
            text,conf,eng=ocr_image(tmp,o.get("lang","en")); os.remove(tmp)
            page.insert_text((36,36),text[:4000],fontsize=1,render_mode=3)
        p=outpath(stem(f)+"_searchable.pdf"); d.save(p); outs.append(p)
    return outs,"Invisible OCR text layer added to scanned pages; original look preserved.",None

# ---------- Word handlers ----------
def docx_text_of(path):
    from docx import Document
    d=Document(path); parts=[p.text for p in d.paragraphs]
    for t in d.tables:
        for r in t.rows: parts.append(" | ".join(c.text for c in r.cells))
    return "\n".join(parts),d
def word_convert(target):
    def h(files,o):
        outs=[]
        for f in files:
            if target in ("pdf","html","rtf","txt") and shutil.which("libreoffice"):
                outs.append(libreoffice_convert(f,target))
            elif target=="txt":
                t,_=docx_text_of(f); p=outpath(stem(f)+".txt"); open(p,"w",encoding="utf-8").write(t); outs.append(p)
            elif target=="md":
                from docx import Document; d=Document(f); lines=[]
                for p in d.paragraphs:
                    s=(p.style.name or "").lower()
                    lines.append(("#"*int(s[-1])+" "+p.text) if s.startswith("heading") and s[-1].isdigit() else p.text)
                for t in d.tables:
                    for r in t.rows: lines.append("| "+" | ".join(c.text for c in r.cells)+" |")
                p=outpath(stem(f)+".md"); open(p,"w",encoding="utf-8").write("\n\n".join(lines)); outs.append(p)
            elif target in ("jpg","png"):
                pdf=libreoffice_convert(f,"pdf"); outs+=pdf_to_images(target)([pdf],o)[0]
            else:
                outs.append(libreoffice_convert(f,target))
        return outs,f"Converted to {target.upper()}"+(" via LibreOffice rendering." if target in("pdf","jpg","png","html","rtf") else "."),None
    return h
def word_merge(files,o):
    from docx import Document
    base=Document(files[0])
    for f in files[1:]:
        base.add_page_break(); other=Document(f)
        for p in other.paragraphs: base.add_paragraph(p.text,style=p.style if p.style.name in [s.name for s in base.styles] else None)
        for t in other.tables:
            nt=base.add_table(rows=0,cols=len(t.columns)); nt.style='Table Grid'
            for r in t.rows:
                cells=nt.add_row().cells
                for i,c in enumerate(r.cells): cells[i].text=c.text
    p=outpath(o.get("name") or "merged.docx"); base.save(p)
    return [p],f"Merged {len(files)} documents (text, headings and tables; complex floating objects may not carry over).",None
def word_extract(kind):
    def h(files,o):
        outs=[]
        for f in files:
            if kind=="images":
                from docx import Document; d=Document(f)
                for rel in d.part.rels.values():
                    if "image" in rel.reltype:
                        p=outpath(stem(f)+"_"+os.path.basename(rel.target_ref))
                        open(p,"wb").write(rel.target_part.blob); outs.append(p)
            else:
                from openpyxl import Workbook; from docx import Document; d=Document(f)
                wb=Workbook(); wb.remove(wb.active)
                for i,t in enumerate(d.tables,1):
                    ws=wb.create_sheet(f"Table{i}")
                    for r in t.rows: ws.append([c.text for c in r.cells])
                if not wb.sheetnames: wb.create_sheet("No tables")
                p=outpath(stem(f)+"_tables.xlsx"); wb.save(p); outs.append(p)
        return outs,f"Extracted {kind}.",None
    return h
def word_edit(kind):
    def h(files,o):
        from docx import Document; outs=[]
        for f in files:
            d=Document(f)
            if kind=="find_replace":
                find,rep=o.get("find",""),o.get("replace","")
                for p in d.paragraphs:
                    for r in p.runs: r.text=r.text.replace(find,rep)
                for t in d.tables:
                    for row in t.rows:
                        for c in row.cells:
                            for p in c.paragraphs:
                                for r in p.runs: r.text=r.text.replace(find,rep)
            elif kind=="clean":
                for p in d.paragraphs:
                    for r in p.runs: r.text=re.sub(r" {2,}"," ",r.text)
                # remove duplicate consecutive blank paragraphs
                prev_blank=False
                for p in list(d.paragraphs):
                    blank=not p.text.strip()
                    if blank and prev_blank: p._element.getparent().remove(p._element)
                    prev_blank=blank
            elif kind in ("page_numbers","header_footer"):
                sec=d.sections[0]
                if o.get("header") is not None: sec.header.paragraphs[0].text=o.get("header","")
                if o.get("footer") is not None: sec.footer.paragraphs[0].text=o.get("footer","")
                if kind=="page_numbers":
                    from docx_gen import add_page_number; add_page_number(sec.footer.paragraphs[0])
            elif kind=="page_setup":
                from docx.shared import Cm; from docx.enum.section import WD_ORIENT
                for sec in d.sections:
                    if o.get("orientation")=="landscape":
                        sec.orientation=WD_ORIENT.LANDSCAPE; sec.page_width,sec.page_height=Cm(29.7),Cm(21)
                    elif o.get("orientation")=="portrait":
                        sec.orientation=WD_ORIENT.PORTRAIT; sec.page_width,sec.page_height=Cm(21),Cm(29.7)
                    if o.get("margin_cm"):
                        m=Cm(float(o["margin_cm"])); sec.top_margin=sec.bottom_margin=sec.left_margin=sec.right_margin=m
            elif kind=="format":
                from docx.shared import Pt
                for p in d.paragraphs:
                    for r in p.runs:
                        if o.get("font"): r.font.name=o["font"]
                        if o.get("size"): r.font.size=Pt(float(o["size"]))
            elif kind=="compress":
                pass
            p=outpath(f"{stem(f)}_{kind}.docx"); d.save(p, ) if False else d.save(p); outs.append(p)
        return outs,f"{kind.replace('_',' ').capitalize()} applied; original preserved.",None
    return h
def docx_metadata(files,o):
    info=[]
    for f in files:
        t,d=docx_text_of(f); cp=d.core_properties
        info.append(f"{os.path.basename(f)}: title={cp.title} author={cp.author} paragraphs={len(d.paragraphs)} tables={len(d.tables)} words={len(t.split())}")
    return [],"Word metadata.","\n".join(info)

# ---------- Excel handlers ----------
def read_book(path):
    from openpyxl import load_workbook
    return load_workbook(path,data_only=False)
def sheet_rows(ws):
    return [[c.value for c in row] for row in ws.iter_rows()]
def excel_convert(target):
    def h(files,o):
        outs=[]
        for f in files:
            if target=="pdf" and shutil.which("libreoffice"):
                outs.append(libreoffice_convert(f,"pdf"))
            elif target in ("jpg","png"):
                pdf=libreoffice_convert(f,"pdf"); outs+=pdf_to_images(target)([pdf],o)[0]
            elif target=="csv":
                wb=read_book(f); ws=wb[o["sheet"]] if o.get("sheet") in wb.sheetnames else wb.active
                p=outpath(stem(f)+".csv")
                with open(p,"w",newline="",encoding="utf-8-sig") as fh:
                    w=csv.writer(fh)
                    for row in sheet_rows(ws): w.writerow(["" if v is None else v for v in row])
                outs.append(p)
            elif target=="txt":
                wb=read_book(f); lines=[]
                for ws in wb.worksheets:
                    lines.append(f"[{ws.title}]")
                    for row in sheet_rows(ws): lines.append("\t".join("" if v is None else str(v) for v in row))
                p=outpath(stem(f)+".txt"); open(p,"w",encoding="utf-8").write("\n".join(lines)); outs.append(p)
            elif target=="html":
                wb=read_book(f); ws=wb.active; html=["<table border='1'>"]
                for row in sheet_rows(ws):
                    html.append("<tr>"+"".join(f"<td>{'' if v is None else v}</td>" for v in row)+"</tr>")
                html.append("</table>"); p=outpath(stem(f)+".html"); open(p,"w",encoding="utf-8").write("\n".join(html)); outs.append(p)
            elif target=="docx":
                from docx import Document; wb=read_book(f); doc=Document()
                for ws in wb.worksheets:
                    doc.add_heading(ws.title,level=2); rows=sheet_rows(ws)
                    if rows:
                        t=doc.add_table(rows=0,cols=max(len(r) for r in rows)); t.style='Table Grid'
                        for row in rows:
                            cells=t.add_row().cells
                            for i,v in enumerate(row): cells[i].text="" if v is None else str(v)
                p=outpath(stem(f)+".docx"); doc.save(p); outs.append(p)
        return outs,f"Converted to {target.upper()}. Formulas preserved in XLSX outputs; value-based formats show stored values.",None
    return h
def csv_to_excel(files,o):
    from openpyxl import Workbook; outs=[]
    for f in files:
        wb=Workbook(); ws=wb.active
        with open(f,encoding="utf-8-sig",newline="") as fh:
            for row in csv.reader(fh): ws.append(row)
        p=outpath(stem(f)+".xlsx"); wb.save(p); outs.append(p)
    return outs,"CSV imported to Excel.",None
def excel_merge(files,o):
    from openpyxl import Workbook; wb=Workbook(); wb.remove(wb.active)
    for f in files:
        src=read_book(f)
        for ws in src.worksheets:
            if o.get("sheets") and ws.title not in str(o["sheets"]).split(","): continue
            title=f"{stem(f)[:12]}_{ws.title}"[:31]; base=title; i=2
            while title in wb.sheetnames: title=f"{base[:28]}_{i}"; i+=1
            nws=wb.create_sheet(title)
            for row in sheet_rows(ws): nws.append(row)
    p=outpath(o.get("name") or "merged.xlsx"); wb.save(p)
    return [p],f"Merged worksheets from {len(files)} file(s) (values; formatting/formulas of source sheets are not copied).",None
def excel_split(kind):
    def h(files,o):
        from openpyxl import Workbook; outs=[]
        for f in files:
            wb=read_book(f)
            if kind=="sheet":
                for ws in wb.worksheets:
                    nwb=Workbook(); nws=nwb.active; nws.title=ws.title
                    for row in sheet_rows(ws): nws.append(row)
                    p=outpath(f"{stem(f)}_{ws.title}.xlsx"); nwb.save(p); outs.append(p)
            elif kind=="rows":
                ws=wb.active; rows=sheet_rows(ws); n=int(o.get("every",100)); header=rows[:1] if o.get("keep_header") else []
                body=rows[1:] if header else rows
                for i in range(0,len(body),n):
                    nwb=Workbook(); nws=nwb.active
                    for r in header+body[i:i+n]: nws.append(r)
                    p=outpath(f"{stem(f)}_rows{i+1}-{min(i+n,len(body))}.xlsx"); nwb.save(p); outs.append(p)
            elif kind=="columns":
                ws=wb.active; rows=sheet_rows(ws); n=int(o.get("every",5)); width=max((len(r) for r in rows),default=0)
                for i in range(0,width,n):
                    nwb=Workbook(); nws=nwb.active
                    for r in rows: nws.append(r[i:i+n])
                    p=outpath(f"{stem(f)}_cols{i+1}-{min(i+n,width)}.xlsx"); nwb.save(p); outs.append(p)
        return outs,f"Split into {len(outs)} file(s).",None
    return h
def excel_clean(kind):
    def h(files,o):
        outs=[]; notes=[]
        for f in files:
            wb=read_book(f); ws=wb[o["sheet"]] if o.get("sheet") in wb.sheetnames else wb.active
            rows=sheet_rows(ws)
            if kind=="dedupe":
                seen=set(); new=[]
                for r in rows:
                    k=tuple(str(v) for v in r)
                    if k not in seen: seen.add(k); new.append(r)
                notes.append(f"removed {len(rows)-len(new)} duplicate row(s)"); rows=new
            elif kind=="blank_rows":
                rows=[r for r in rows if any(v not in (None,"") for v in r)]
            elif kind=="blank_cols":
                width=max((len(r) for r in rows),default=0)
                keep=[i for i in range(width) if any(i<len(r) and r[i] not in (None,"") for r in rows)]
                rows=[[r[i] if i<len(r) else None for i in keep] for r in rows]
            elif kind=="sort":
                col=int(o.get("column",1))-1; header,body=rows[:1],rows[1:]
                body.sort(key=lambda r:(r[col] is None,str(r[col]) if col<len(r) else ""),reverse=bool(o.get("descending")))
                rows=header+body
            elif kind=="filter":
                col=int(o.get("column",1))-1; q=str(o.get("contains","")).lower()
                rows=rows[:1]+[r for r in rows[1:] if col<len(r) and q in str(r[col]).lower()]
            elif kind=="find_replace":
                rows=[[str(v).replace(o.get("find",""),o.get("replace","")) if isinstance(v,str) else v for v in r] for r in rows]
            elif kind=="trim":
                rows=[[v.strip() if isinstance(v,str) else v for v in r] for r in rows]
                rows=[[re.sub(r" {2,}"," ",v) if isinstance(v,str) else v for v in r] for r in rows]
            elif kind=="text_to_number":
                def conv(v):
                    if isinstance(v,str):
                        try: return int(v.replace(",",""))
                        except Exception:
                            try: return float(v.replace(",",""))
                            except Exception: return v
                    return v
                rows=[[conv(v) for v in r] for r in rows]
            elif kind=="clean":
                rows=[[v.strip() if isinstance(v,str) else v for v in r] for r in rows]
                rows=[r for r in rows if any(v not in (None,"") for v in r)]
                seen=set(); new=[]
                for r in rows:
                    k=tuple(str(v) for v in r)
                    if k not in seen: seen.add(k); new.append(r)
                rows=new
            ws.delete_rows(1,ws.max_row)
            for r in rows: ws.append(r)
            p=outpath(f"{stem(f)}_{kind}.xlsx"); wb.save(p); outs.append(p)
        return outs,f"{kind.replace('_',' ').capitalize()} applied. "+"; ".join(notes),None
    return h
def excel_format(files,o):
    from openpyxl.styles import Font,PatternFill,Alignment
    outs=[]
    for f in files:
        wb=read_book(f)
        for ws in wb.worksheets:
            for cell in ws[1]:
                cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="2E75B6")
                cell.alignment=Alignment(horizontal="center")
            ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            for col in ws.columns:
                width=max(10,min(45,max((len(str(c.value)) if c.value is not None else 0) for c in col)+2))
                ws.column_dimensions[col[0].column_letter].width=width
            if o.get("chart"):
                from openpyxl.chart import BarChart,Reference
                chart=BarChart(); chart.title=o.get("chart_title","Chart")
                data=Reference(ws,min_col=2,min_row=1,max_row=min(ws.max_row,30))
                cats=Reference(ws,min_col=1,min_row=2,max_row=min(ws.max_row,30))
                chart.add_data(data,titles_from_data=True); chart.set_categories(cats)
                ws.add_chart(chart,"H2")
        p=outpath(stem(f)+"_formatted.xlsx"); wb.save(p); outs.append(p)
    return outs,"Header formatting, auto column widths, freeze panes and filters applied"+(" with bar chart." if o.get("chart") else "."),None
def excel_analyze(kind):
    def h(files,o):
        reports=[]
        for f in files:
            wb=read_book(f)
            if kind=="metadata":
                reports.append(f"{os.path.basename(f)}: sheets={wb.sheetnames} creator={wb.properties.creator} title={wb.properties.title}")
                continue
            ws=wb.active; rows=sheet_rows(ws)
            if kind=="duplicates":
                from collections import Counter
                c=Counter(tuple(str(v) for v in r) for r in rows)
                dups=[k for k,v in c.items() if v>1]
                reports.append(f"{os.path.basename(f)}: {len(dups)} duplicated row pattern(s)")
                reports+=["  "+" | ".join(k) for k in dups[:20]]
            elif kind=="missing":
                width=max((len(r) for r in rows),default=0)
                for i in range(width):
                    miss=sum(1 for r in rows[1:] if i>=len(r) or r[i] in (None,""))
                    reports.append(f"Column {i+1} ({rows[0][i] if rows and i<len(rows[0]) else ''}): {miss} missing of {max(0,len(rows)-1)}")
            elif kind=="headers":
                reports.append(f"{os.path.basename(f)} detected headers: {rows[0] if rows else []}")
            elif kind=="formulas":
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value,str) and c.value.startswith("="):
                            reports.append(f"{c.coordinate}: {c.value}")
                if not reports: reports.append("No formulas found.")
        return [],f"{kind.capitalize()} report.","\n".join(reports)[:20000]
    return h
def formula_help(files,o):
    q=(o.get("describe") or "").lower()
    rules=[("total|sum","=SUM(B2:B100)  — add a column. For row-wise: =SUM(B2:D2)"),
           ("average|mean","=AVERAGE(B2:B100)"),
           ("multiply|quantity.*price|total price","=B2*C2  (quantity × unit price), then =SUM(D2:D100) for grand total"),
           ("count if|how many.*if","=COUNTIF(A2:A100,\"criteria\")"),
           ("sum if|total.*where|total.*for","=SUMIF(A2:A100,\"criteria\",B2:B100)  /  =SUMIFS(B2:B100,A2:A100,\"x\",C2:C100,\">0\")"),
           ("lookup|find.*price|vlookup","=XLOOKUP(A2,Products!A:A,Products!B:B,\"Not found\")  (older Excel: =VLOOKUP(A2,Products!A:B,2,FALSE))"),
           ("index|match","=INDEX(B2:B100,MATCH(A2,A2:A100,0))"),
           ("if |condition|pass|fail","=IF(B2>=50,\"Pass\",\"Fail\")"),
           ("round","=ROUND(B2,2)"),("maximum|highest","=MAX(B2:B100)"),("minimum|lowest","=MIN(B2:B100)"),
           ("join|combine|concat","=CONCAT(A2,\" \",B2)"),("today|current date","=TODAY()"),
           ("count","=COUNTA(A2:A100)  (non-empty)  /  =COUNT(B2:B100)  (numbers only)"),
           ("date","=DATE(2026,12,26)  /  format with =TEXT(A2,\"dd-mmm-yyyy\")")]
    hits=[v for k,v in rules if re.search(k,q)]
    return [],"Suggested formula(s) — adjust ranges to your sheet.","\n".join(hits) or "Describe e.g. 'total price by multiplying quantity by unit price'. Supported: SUM, AVERAGE, COUNT, IF, SUMIF(S), COUNTIF, VLOOKUP, XLOOKUP, INDEX/MATCH, ROUND, MAX, MIN, CONCAT, TEXT, TODAY, DATE."

# ---------- Image handlers ----------
def image_convert(fmt):
    def h(files,o):
        outs=[]
        for f in files:
            im=Image.open(f)
            if fmt in ("jpg","jpeg"): im=im.convert("RGB")
            elif fmt=="png": im=im.convert("RGBA")
            p=outpath(stem(f)+"."+fmt)
            im.save(p,quality=int(o.get("quality",90))) if fmt in("jpg","webp") else im.save(p)
            outs.append(p)
        return outs,f"Converted to {fmt.upper()}, aspect ratio preserved.",None
    return h
def image_edit(kind):
    def h(files,o):
        outs=[]
        for f in files:
            im=Image.open(f)
            if kind=="compress":
                im=im.convert("RGB"); maxw=int(o.get("max_width",1600))
                if im.width>maxw: im=im.resize((maxw,int(im.height*maxw/im.width)))
                p=outpath(stem(f)+"_compressed.jpg"); im.save(p,quality=int(o.get("quality",70)),optimize=True)
            elif kind=="resize":
                w=int(o.get("width",800)); hgt=int(o.get("height",0) or im.height*w/im.width)
                im=im.resize((w,hgt)); p=outpath(stem(f)+"_resized"+ext(f)); im.save(p)
            elif kind=="crop":
                x,y=int(o.get("x",0)),int(o.get("y",0)); w=int(o.get("width",im.width-x)); hgt=int(o.get("height",im.height-y))
                im=im.crop((x,y,x+w,y+hgt)); p=outpath(stem(f)+"_cropped"+ext(f)); im.save(p)
            elif kind=="rotate":
                im=im.rotate(-int(o.get("degrees",90)),expand=True); p=outpath(stem(f)+"_rotated"+ext(f)); im.save(p)
            elif kind=="flip":
                im=ImageOps.mirror(im) if o.get("direction")!="vertical" else ImageOps.flip(im)
                p=outpath(stem(f)+"_flipped"+ext(f)); im.save(p)
            elif kind=="enhance":
                im=ImageEnhance.Contrast(im.convert("RGB")).enhance(float(o.get("contrast",1.2)))
                im=ImageEnhance.Sharpness(im).enhance(float(o.get("sharpness",1.5)))
                im=ImageEnhance.Color(im).enhance(float(o.get("color",1.1)))
                p=outpath(stem(f)+"_enhanced.jpg"); im.save(p,quality=92)
            elif kind=="upscale":
                scale=float(o.get("scale",2)); im=im.resize((int(im.width*scale),int(im.height*scale)),Image.LANCZOS)
                p=outpath(stem(f)+"_upscaled"+ext(f)); im.save(p)
            elif kind=="remove_background":
                im=im.convert("RGBA"); px=im.load(); tol=int(o.get("tolerance",28))
                corners=[px[0,0],px[im.width-1,0],px[0,im.height-1],px[im.width-1,im.height-1]]
                bg=tuple(sum(c[i] for c in corners)//4 for i in range(3))
                data=[]
                for r,g,b,a in im.getdata():
                    dist=max(abs(r-bg[0]),abs(g-bg[1]),abs(b-bg[2]))
                    data.append((r,g,b,0 if dist<=tol else a))
                im.putdata(data); p=outpath(stem(f)+"_nobg.png"); im.save(p)
            elif kind=="watermark":
                im=im.convert("RGB"); dr=ImageDraw.Draw(im)
                dr.text((20,im.height-50),o.get("text","Watermark"),fill=(255,0,0))
                p=outpath(stem(f)+"_watermarked.jpg"); im.save(p,quality=92)
            outs.append(p)
        note="Background removal is corner-colour based — best on plain backgrounds; complex scenes need review." if kind=="remove_background" else f"{kind.replace('_',' ').capitalize()} applied."
        return outs,note,None
    return h
def image_info(files,o):
    lines=[]
    for f in files:
        im=Image.open(f)
        lines.append(f"{os.path.basename(f)}: {im.format} {im.width}x{im.height} mode={im.mode} size={os.path.getsize(f)} bytes info={ {k:str(v)[:80] for k,v in im.info.items()} }")
    return [],"Image information / metadata.","\n".join(lines)

# ---------- Compare / files / create ----------
def text_of(path):
    e=ext(path)
    if e==".pdf":
        d=pdf_doc(path); return "\n".join(p.get_text() for p in d)
    if e in (".docx",".doc"): return docx_text_of(path)[0]
    if e in (".xlsx",".xls"):
        wb=read_book(path); return "\n".join("\t".join("" if v is None else str(v) for v in r) for ws in wb.worksheets for r in sheet_rows(ws))
    return open(path,encoding="utf-8",errors="ignore").read()
def compare(files,o):
    if len(files)<2: raise RuntimeError("Upload two documents to compare.")
    a,b=text_of(files[0]).splitlines(),text_of(files[1]).splitlines()
    diff=list(difflib.unified_diff(a,b,fromfile=os.path.basename(files[0]),tofile=os.path.basename(files[1]),lineterm=""))
    added=sum(1 for d in diff if d.startswith("+") and not d.startswith("+++"))
    removed=sum(1 for d in diff if d.startswith("-") and not d.startswith("---"))
    p=outpath("comparison.txt"); open(p,"w",encoding="utf-8").write("\n".join(diff) or "No differences.")
    return [p],f"Comparison: {added} added line(s), {removed} removed/changed line(s).","\n".join(diff)[:20000] or "Documents are identical in extracted text."
def excel_compare(files,o):
    if len(files)<2: raise RuntimeError("Upload two Excel files.")
    wa,wb=read_book(files[0]),read_book(files[1]); lines=[]
    for name in sorted(set(wa.sheetnames)|set(wb.sheetnames)):
        if name not in wa.sheetnames: lines.append(f"Sheet {name}: only in second file"); continue
        if name not in wb.sheetnames: lines.append(f"Sheet {name}: only in first file"); continue
        ra,rb=sheet_rows(wa[name]),sheet_rows(wb[name])
        for i in range(max(len(ra),len(rb))):
            for j in range(max(len(ra[i]) if i<len(ra) else 0,len(rb[i]) if i<len(rb) else 0)):
                va=ra[i][j] if i<len(ra) and j<len(ra[i]) else None
                vb=rb[i][j] if i<len(rb) and j<len(rb[i]) else None
                if str(va)!=str(vb): lines.append(f"{name}!R{i+1}C{j+1}: '{va}' -> '{vb}'")
    p=outpath("excel_comparison.txt"); open(p,"w",encoding="utf-8").write("\n".join(lines) or "No cell differences.")
    return [p],f"{len(lines)} differing cell(s)/sheet(s).","\n".join(lines)[:20000] or "No differences."
def zip_files(files,o):
    p=outpath(o.get("name") or "archive.zip")
    with zipfile.ZipFile(p,"w",zipfile.ZIP_DEFLATED) as z:
        for f in files: z.write(f,os.path.basename(f))
    return [p],f"{len(files)} file(s) compressed into ZIP.",None
def unzip_files(files,o):
    outs=[]
    for f in files:
        with zipfile.ZipFile(f) as z:
            for name in z.namelist():
                if name.endswith("/") or ".." in name: continue
                p=outpath(os.path.basename(name)); open(p,"wb").write(z.read(name)); outs.append(p)
    return outs,f"Extracted {len(outs)} file(s). Macros/scripts are never executed.",None
def file_info(files,o):
    lines=[]; hashes={}
    for f in files:
        h=hashlib.sha256(open(f,"rb").read()).hexdigest(); hashes.setdefault(h,[]).append(os.path.basename(f))
        lines.append(f"{os.path.basename(f)}: {ext(f) or 'unknown'} {os.path.getsize(f)} bytes sha256={h[:16]}…")
    dups=[v for v in hashes.values() if len(v)>1]
    if dups: lines.append("Duplicates: "+str(dups))
    return [],"File identification, sizes and duplicate detection.","\n".join(lines)
def create_doc(kind):
    def h(files,o):
        title=o.get("title","Document"); body=o.get("body","")
        if kind=="docx":
            from docx import Document; d=Document(); d.add_heading(title,level=1)
            for para in body.split("\n"):
                if para.strip(): d.add_paragraph(para)
            if o.get("table"):
                rows=[r.split(",") for r in o["table"].splitlines() if r.strip()]
                t=d.add_table(rows=0,cols=max(len(r) for r in rows)); t.style='Table Grid'
                for r in rows:
                    cells=t.add_row().cells
                    for i,v in enumerate(r): cells[i].text=v.strip()
            p=outpath(title+".docx"); d.save(p)
        elif kind=="xlsx":
            from openpyxl import Workbook; wb=Workbook(); ws=wb.active; ws.title=title[:31]
            for r in (o.get("table") or "Item,Quantity,Unit Price,Total\nExample,1,100,=B2*C2").splitlines():
                ws.append([c.strip() for c in r.split(",")])
            p=outpath(title+".xlsx"); wb.save(p)
            return excel_format([p],o)
        elif kind=="pdf":
            import fitz; d=fitz.open(); page=d.new_page()
            page.insert_textbox(fitz.Rect(56,56,540,780),title+"\n\n"+body,fontsize=12)
            p=outpath(title+".pdf"); d.save(p)
        elif kind=="letter":
            from docx import Document; d=Document()
            d.add_paragraph(o.get("date","")); d.add_paragraph(o.get("to","Recipient"))
            d.add_heading(title,level=2)
            for para in body.split("\n"):
                if para.strip(): d.add_paragraph(para)
            d.add_paragraph("Sincerely,"); d.add_paragraph(o.get("from",""))
            p=outpath(title+".docx"); d.save(p)
        return [p],f"Created {kind.upper()} document '{title}'.",None
    return h

def pdf_sign(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); page=d[int(o.get("page",len(d)))-1]
        x,y=float(o.get("x",360)),float(o.get("y",720))
        page.insert_text((x,y),o.get("signature","Signed"),fontsize=int(o.get("size",22)),
                         fontname="tibo",color=(0.05,0.15,0.55))
        page.draw_line(fitz.Point(x,y+8),fitz.Point(x+180,y+8),color=(0.05,0.15,0.55))
        if o.get("date"): page.insert_text((x,y+26),str(o["date"]),fontsize=10)
        p=outpath(stem(f)+"_signed.pdf"); d.save(p); outs.append(p)
    return outs,"Signature stamped on selected page (visual signature, not a cryptographic digital signature).",None
def pdf_redact(files,o):
    import fitz; outs=[]; total=0
    q=o.get("find","")
    if not q: raise RuntimeError("Write the text to blacken/redact.")
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for page in d:
            for rect in page.search_for(q):
                page.add_redact_annot(rect,fill=(0,0,0)); total+=1
            page.apply_redactions()
        p=outpath(stem(f)+"_redacted.pdf"); d.save(p,garbage=4,deflate=True); outs.append(p)
    return outs,f"Redacted {total} occurrence(s) of the text — content underneath is removed, not just covered.",None
def pdf_remove_metadata(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); d.set_metadata({})
        p=outpath(stem(f)+"_no-metadata.pdf"); d.save(p); outs.append(p)
    return outs,"All document metadata removed.",None
def pdf_grayscale(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); nd=fitz.open()
        for page in d:
            pix=page.get_pixmap(dpi=int(o.get("dpi",180)),colorspace=fitz.csGRAY)
            np=nd.new_page(width=page.rect.width,height=page.rect.height)
            np.insert_image(np.rect,pixmap=pix)
        p=outpath(stem(f)+"_grayscale.pdf"); nd.save(p,deflate=True); outs.append(p)
    return outs,"Converted to grayscale (pages rendered as images; text is no longer selectable).",None
def pdf_reverse(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); d.select(list(range(len(d)-1,-1,-1)))
        p=outpath(stem(f)+"_reversed.pdf"); d.save(p); outs.append(p)
    return outs,"Page order reversed.",None
def pdf_flatten(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); nd=fitz.open()
        for page in d:
            pix=page.get_pixmap(dpi=int(o.get("dpi",200)))
            np=nd.new_page(width=page.rect.width,height=page.rect.height)
            np.insert_image(np.rect,pixmap=pix)
        p=outpath(stem(f)+"_flattened.pdf"); nd.save(p,deflate=True); outs.append(p)
    return outs,"Flattened: forms/annotations baked into page content.",None
def qr_create(files,o):
    from reportlab.graphics.barcode import qr
    from reportlab.graphics.shapes import Drawing
    from reportlab.graphics import renderPDF
    from reportlab.pdfgen import canvas
    text=o.get("text","https://office-studio.onrender.com")
    p=outpath("qrcode.pdf"); c=canvas.Canvas(p,pagesize=(300,340))
    d=Drawing(220,220); d.add(qr.QrCodeWidget(text))
    renderPDF.draw(d,c,40,80); c.setFont("Helvetica",10); c.drawCentredString(150,55,text[:60]); c.save()
    return [p],"QR code PDF created.",text
def password_gen(files,o):
    import secrets,string
    n=int(o.get("length",16)); alphabet=string.ascii_letters+string.digits+"!@#$%&*"
    pw="".join(secrets.choice(alphabet) for _ in range(n))
    return [],"Strong random password generated (shown once, not stored).",pw

def pdf_crop(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for page in d:
            r=page.rect; mx=r.width*float(o.get("margin_percent",10))/100; my=r.height*float(o.get("margin_percent",10))/100
            page.set_cropbox(fitz.Rect(r.x0+mx,r.y0+my,r.x1-mx,r.y1-my))
        p=outpath(stem(f)+"_cropped.pdf"); d.save(p); outs.append(p)
    return outs,f"Cropped {o.get('margin_percent',10)}% margin from every page.",None
def pdf_to_markdown(files,o):
    outs=[]; texts=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); lines=[]
        for i,page in enumerate(d):
            lines.append(f"\n## Page {i+1}\n")
            for block in page.get_text("blocks"):
                t=block[4].strip()
                if t: lines.append(t)
        md="\n\n".join(lines); texts.append(md)
        p=outpath(stem(f)+".md"); open(p,"w",encoding="utf-8").write(md); outs.append(p)
    return outs,"PDF converted to Markdown (headings/pages preserved as sections).","\n".join(texts)[:15000]
def ai_text_tool(kind):
    def h(files,o):
        import ai_provider
        text=o.get("text","")
        if files: text=text_of(files[0])[:12000]
        if not text.strip(): raise RuntimeError("Upload a document or paste text in options.")
        if kind=="summarize":
            prompt=f"Summarize this document in clear bullet points, keeping key numbers and names:\n\n{text}"
        else:
            prompt=f"Translate this text to {o.get('language','Bangla')}, keeping formatting and numbers:\n\n{text}"
        out,src=ai_provider.call_ai(prompt)
        if not out: raise RuntimeError("LLM unavailable right now ("+src+"). Add your Gemini/OpenRouter key in AI settings for reliable AI.")
        p=outpath(kind+".txt"); open(p,"w",encoding="utf-8").write(out)
        return [p],f"AI {kind} done via {src}.",out[:15000]
    return h
def html_to_pdf(files,o):
    import fitz,urllib.request,re as _re
    url=o.get("url","")
    if files: html=open(files[0],encoding="utf-8",errors="ignore").read()
    elif url:
        req=urllib.request.Request(url,headers={"User-Agent":"OfficeStudio/1.0"})
        html=urllib.request.urlopen(req,timeout=30).read().decode("utf-8","ignore")
    else: raise RuntimeError("Give a webpage URL or upload an HTML file.")
    text=_re.sub(r"<script.*?</script>|<style.*?</style>","",html,flags=_re.S|_re.I)
    text=_re.sub(r"<[^>]+>","\n",text); text=_re.sub(r"\n{3,}","\n\n",text).strip()
    d=fitz.open(); lines=text.splitlines()
    for i in range(0,max(1,len(lines)),45):
        page=d.new_page(); page.insert_textbox(fitz.Rect(50,50,545,790),"\n".join(lines[i:i+45]),fontsize=11)
    p=outpath("webpage.pdf"); d.save(p)
    return [p],"Webpage converted to PDF (readable text layout; complex page design is simplified).",None
def pdf_form_fill(files,o):
    outs=[]; info=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); fields=[]
        for page in d:
            for w in page.widgets() or []:
                fields.append(w.field_name)
                if o.get("field") and w.field_name==o["field"]:
                    w.field_value=o.get("value",""); w.update()
        info.append(f"{os.path.basename(f)} fields: {fields or 'none found'}")
        p=outpath(stem(f)+"_filled.pdf"); d.save(p); outs.append(p)
    return outs,"Form fields listed"+(" and filled." if o.get("field") else ". Fill by giving field + value."),"\n".join(info)

def pdf_alternate(files,o):
    import fitz
    if len(files)<2: raise RuntimeError("Upload at least 2 PDFs to alternate/mix pages.")
    docs=[pdf_doc(f,o.get("password","")) for f in files]; out=fitz.open()
    for i in range(max(len(d) for d in docs)):
        for d in docs:
            if i<len(d): out.insert_pdf(d,from_page=i,to_page=i)
    p=outpath("alternated-mixed.pdf"); out.save(p)
    return [p],f"Wove pages from {len(files)} PDFs into {len(out)} pages.",None
def pdf_split_bookmarks(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); toc=d.get_toc()
        if not toc: raise RuntimeError("This PDF has no bookmarks to split by.")
        starts=sorted(set(t[2]-1 for t in toc if t[2]>=1))
        for i,st in enumerate(starts):
            en=(starts[i+1]-1) if i+1<len(starts) else len(d)-1
            nd=fitz.open(); nd.insert_pdf(d,from_page=st,to_page=en)
            title=[t[1] for t in toc if t[2]-1==st][0]
            p=outpath(re.sub(r"[^\w\- ]","_",title)[:50]+".pdf"); nd.save(p); outs.append(p)
    return outs,f"Split by bookmarks into {len(outs)} PDFs.",None
def pdf_header_footer(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for i,page in enumerate(d):
            if o.get("header"): page.insert_text((50,32),str(o["header"]),fontsize=10,color=(0.3,0.3,0.3))
            foot=str(o.get("footer","")).replace("{page}",str(i+1)).replace("{total}",str(len(d)))
            if foot: page.insert_text((50,page.rect.height-28),foot,fontsize=10,color=(0.3,0.3,0.3))
        p=outpath(stem(f)+"_header-footer.pdf"); d.save(p); outs.append(p)
    return outs,"Header/footer applied. Use {page} and {total} in footer text.",None
def pdf_bates(files,o):
    outs=[]; n=int(o.get("start",1)); prefix=o.get("prefix","")
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for page in d:
            page.insert_text((page.rect.width-150,page.rect.height-28),f"{prefix}{n:06d}",fontsize=10)
            n+=1
        p=outpath(stem(f)+"_bates.pdf"); d.save(p); outs.append(p)
    return outs,"Bates numbering applied across files in order.",None
def pdf_nup(files,o):
    import fitz,math; outs=[]; per=int(o.get("per_sheet",2))
    cols=1 if per==1 else 2; rows=math.ceil(per/cols)
    for f in files:
        d=pdf_doc(f,o.get("password","")); nd=fitz.open()
        W,H=(842,595) if per==2 else (595,842)
        for i in range(0,len(d),per):
            page=nd.new_page(width=W,height=H)
            for j in range(per):
                if i+j>=len(d): break
                cw,ch=W/cols,H/rows; x=(j%cols)*cw; y=(j//cols)*ch
                page.show_pdf_page(fitz.Rect(x+8,y+8,x+cw-8,y+ch-8),d,i+j)
        p=outpath(stem(f)+f"_{per}up.pdf"); nd.save(p); outs.append(p)
    return outs,f"{per} pages per sheet layout created.",None
def pdf_booklet(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); n=len(d)
        total=((n+3)//4)*4; order=[]
        lo,hi=0,total-1
        while lo<hi:
            order+=[hi,lo,lo+1,hi-1]; lo+=2; hi-=2
        nd=fitz.open()
        for idx in order:
            if idx<n: nd.insert_pdf(d,from_page=idx,to_page=idx)
            else: nd.new_page(width=d[0].rect.width,height=d[0].rect.height)
        p=outpath(stem(f)+"_booklet-order.pdf"); nd.save(p); outs.append(p)
    return outs,"Pages reordered for booklet printing (print double-sided, fold & staple).",None
def pdf_resize_pages(files,o):
    import fitz; outs=[]; sizes={"a4":(595,842),"a5":(420,595),"letter":(612,792),"legal":(612,1008)}
    W,H=sizes.get(str(o.get("size","a4")).lower(),(595,842))
    for f in files:
        d=pdf_doc(f,o.get("password","")); nd=fitz.open()
        for i in range(len(d)):
            page=nd.new_page(width=W,height=H)
            page.show_pdf_page(fitz.Rect(24,24,W-24,H-24),d,i)
        p=outpath(stem(f)+"_resized.pdf"); nd.save(p); outs.append(p)
    return outs,f"All pages resized to {str(o.get('size','A4')).upper()} with margins.",None
def pdf_flip(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); nd=fitz.open()
        for page in d:
            pix=page.get_pixmap(dpi=170); im=Image.open(io.BytesIO(pix.tobytes("png")))
            im=ImageOps.mirror(im) if o.get("direction")!="vertical" else ImageOps.flip(im)
            np=nd.new_page(width=page.rect.width,height=page.rect.height)
            buf=io.BytesIO(); im.save(buf,"PNG"); np.insert_image(np.rect,stream=buf.getvalue())
        p=outpath(stem(f)+"_flipped.pdf"); nd.save(p); outs.append(p)
    return outs,"Pages mirrored.",None
def pdf_remove_annotations(files,o):
    outs=[]; n=0
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        for page in d:
            for a in list(page.annots() or []): page.delete_annot(a); n+=1
        p=outpath(stem(f)+"_no-annotations.pdf"); d.save(p); outs.append(p)
    return outs,f"Removed {n} annotation(s).",None
def pdf_remove_blank(files,o):
    outs=[]; removed=0
    for f in files:
        d=pdf_doc(f,o.get("password","")); keep=[]
        for i,page in enumerate(d):
            if page.get_text().strip() or page.get_images(): keep.append(i)
            else: removed+=1
        if keep: d.select(keep)
        p=outpath(stem(f)+"_no-blank.pdf"); d.save(p); outs.append(p)
    return outs,f"Removed {removed} blank page(s).",None
def pdf_add_blank(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); pos=int(o.get("after_page",len(d)))
        d.new_page(pno=min(pos,len(d)),width=d[0].rect.width,height=d[0].rect.height)
        p=outpath(stem(f)+"_blank-added.pdf"); d.save(p); outs.append(p)
    return outs,"Blank page inserted.",None
def pdf_overlay(files,o):
    import fitz
    if len(files)<2: raise RuntimeError("Upload base PDF first, overlay PDF second.")
    base=pdf_doc(files[0],o.get("password","")); over=pdf_doc(files[1],o.get("password",""))
    for i,page in enumerate(base):
        page.show_pdf_page(page.rect,over,min(i,len(over)-1))
    p=outpath("overlaid.pdf"); base.save(p)
    return [p],"Second PDF overlaid on the first, page by page.",None
def pdf_sanitize(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); d.set_metadata({})
        for page in d:
            for a in list(page.annots() or []): page.delete_annot(a)
        try:
            for i in range(d.embfile_count()): d.embfile_del(0)
        except Exception: pass
        p=outpath(stem(f)+"_sanitized.pdf"); d.save(p,garbage=4,deflate=True,clean=True); outs.append(p)
    return outs,"Sanitized: metadata, annotations and embedded files removed.",None
def pdf_single_page(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); W=max(pg.rect.width for pg in d)
        H=sum(pg.rect.height for pg in d); nd=fitz.open(); page=nd.new_page(width=W,height=H); y=0
        for i,pg in enumerate(d):
            page.show_pdf_page(fitz.Rect(0,y,W,y+pg.rect.height),d,i); y+=pg.rect.height
        p=outpath(stem(f)+"_single-page.pdf"); nd.save(p); outs.append(p)
    return outs,"All pages stacked into one tall page.",None
def pdf_invert(files,o):
    import fitz; outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password","")); nd=fitz.open()
        for page in d:
            pix=page.get_pixmap(dpi=170); im=ImageOps.invert(Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB"))
            np=nd.new_page(width=page.rect.width,height=page.rect.height)
            buf=io.BytesIO(); im.save(buf,"PNG"); np.insert_image(np.rect,stream=buf.getvalue())
        p=outpath(stem(f)+"_inverted.pdf"); nd.save(p); outs.append(p)
    return outs,"Colours inverted (dark-mode style).",None
def pdf_bookmarks(files,o):
    outs=[]
    for f in files:
        d=pdf_doc(f,o.get("password",""))
        if o.get("bookmarks"):
            toc=[]
            for ln in str(o["bookmarks"]).splitlines():
                if ":" in ln:
                    title,pg=ln.rsplit(":",1)
                    try: toc.append([1,title.strip(),int(pg)])
                    except Exception: pass
            if toc: d.set_toc(toc)
        p=outpath(stem(f)+"_bookmarks.pdf"); d.save(p); outs.append(p)
    return outs,"Bookmarks set. Format per line: Title: page-number",str(pdf_doc(files[0]).get_toc()) if files else None

# ---------- Registry ----------
TOOLS={}
def reg(cat,name,desc,accept,handler,options=None):
    TOOLS[name]={"category":cat,"name":name,"description":desc,"accept":accept,"handler":handler,"options":options or []}
P="pages (e.g. 1,3,5-8)"; PW="password (if protected)"
reg("PDF Tools","PDF to Word","Editable DOCX reconstruction",".pdf",pdf_to_docx,[PW])
reg("PDF Tools","PDF to Excel","Tables to XLSX sheets",".pdf",pdf_to_xlsx,[PW])
reg("PDF Tools","PDF to PowerPoint","Page slides + text",".pdf",pdf_to_pptx,[PW])
reg("PDF Tools","PDF to JPG","Render pages as JPG",".pdf",pdf_to_images("jpg"),[P,"dpi"])
reg("PDF Tools","PDF to PNG","Render pages as PNG",".pdf",pdf_to_images("png"),[P,"dpi"])
reg("PDF Tools","Merge PDFs","Combine PDFs in order",".pdf",merge_pdfs,["name"])
reg("PDF Tools","Split PDF","Every page / ranges / every N",".pdf",split_pdf,["ranges (1-3;4-8)","every","pages"])
reg("PDF Tools","Extract PDF Pages","Keep selected pages",".pdf",pdf_pages_op("extract"),[P])
reg("PDF Tools","Reorder PDF Pages","New order e.g. 3,1,2",".pdf",pdf_pages_op("reorder"),["order"])
reg("PDF Tools","Rotate PDF Pages","90/180/270 degrees",".pdf",pdf_pages_op("rotate"),[P,"degrees"])
reg("PDF Tools","Delete PDF Pages","Remove selected pages",".pdf",pdf_pages_op("delete"),[P])
reg("PDF Tools","Compress PDF","Recompress images",".pdf",compress_pdf,["quality","max_width"])
reg("PDF Tools","Protect PDF","AES-256 password",".pdf",protect_pdf,["new_password"])
reg("PDF Tools","Remove PDF Password","With correct password",".pdf",unlock_pdf,[PW])
reg("PDF Tools","Add Page Numbers","Footer numbering",".pdf",pdf_stamp("page_numbers"))
reg("PDF Tools","Add Watermark","Text watermark",".pdf",pdf_stamp("watermark"),["text","size"])
reg("PDF Tools","Add Text to PDF","Stamp text on pages",".pdf",pdf_stamp("add_text"),["text","x","y","size"])
reg("PDF Tools","Extract PDF Images","Embedded images out",".pdf",pdf_extract_images)
reg("PDF Tools","Extract PDF Text","Plain text out",".pdf",pdf_text)
reg("PDF Tools","Extract PDF Tables","Tables to Excel",".pdf",pdf_to_xlsx)
reg("PDF Tools","Search in PDF","Find text occurrences",".pdf",pdf_search,["query"])
reg("PDF Tools","Compare PDFs","Text differences",".pdf",compare)
reg("PDF Tools","Repair PDF","Rebuild structure",".pdf",pdf_repair)
reg("PDF Tools","PDF Metadata","View / set title & author",".pdf",pdf_metadata,["title","author"])
reg("Word Tools","Word to PDF","LibreOffice rendering",".docx,.doc",word_convert("pdf"))
reg("Word Tools","Word to JPG","Rendered pages",".docx,.doc",word_convert("jpg"),["dpi"])
reg("Word Tools","Word to PNG","Rendered pages",".docx,.doc",word_convert("png"),["dpi"])
reg("Word Tools","Word to HTML","Web page",".docx,.doc",word_convert("html"))
reg("Word Tools","Word to TXT","Plain text",".docx,.doc",word_convert("txt"))
reg("Word Tools","Word to RTF","Rich text",".docx,.doc",word_convert("rtf"))
reg("Word Tools","Word to Markdown","Markdown text",".docx",word_convert("md"))
reg("Word Tools","Compare Word Documents","Differences",".docx",compare)
reg("Word Tools","Merge Word Documents","Combine DOCX files",".docx",word_merge,["name"])
reg("Word Tools","Extract Word Images","Images out",".docx",word_extract("images"))
reg("Word Tools","Extract Word Tables","Tables to Excel",".docx",word_extract("tables"))
reg("Word Tools","Find & Replace (Word)","Replace text",".docx",word_edit("find_replace"),["find","replace"])
reg("Word Tools","Clean Word Document","Extra spaces & blank paragraphs",".docx",word_edit("clean"))
reg("Word Tools","Word Header/Footer & Page Numbers","Manage header/footer",".docx",word_edit("page_numbers"),["header","footer"])
reg("Word Tools","Word Page Setup","Orientation & margins",".docx",word_edit("page_setup"),["orientation","margin_cm"])
reg("Word Tools","Word Font Formatting","Font family & size",".docx",word_edit("format"),["font","size"])
reg("Word Tools","Word Metadata","Document properties",".docx",docx_metadata)
reg("Excel Tools","Excel to PDF","LibreOffice rendering",".xlsx,.xls",excel_convert("pdf"))
reg("Excel Tools","Excel to Word","Sheets as tables",".xlsx",excel_convert("docx"))
reg("Excel Tools","Excel to JPG","Rendered sheets",".xlsx",excel_convert("jpg"),["dpi"])
reg("Excel Tools","Excel to PNG","Rendered sheets",".xlsx",excel_convert("png"),["dpi"])
reg("Excel Tools","Excel to CSV","First/selected sheet",".xlsx",excel_convert("csv"),["sheet"])
reg("Excel Tools","CSV to Excel","Import CSV",".csv",csv_to_excel)
reg("Excel Tools","Excel to HTML","HTML table",".xlsx",excel_convert("html"))
reg("Excel Tools","Excel to TXT","Tab-separated text",".xlsx",excel_convert("txt"))
reg("Excel Tools","Merge Excel Files","Combine worksheets",".xlsx",excel_merge,["name","sheets"])
reg("Excel Tools","Split Excel by Worksheet","One file per sheet",".xlsx",excel_split("sheet"))
reg("Excel Tools","Split Excel by Rows","Every N rows",".xlsx",excel_split("rows"),["every","keep_header"])
reg("Excel Tools","Split Excel by Columns","Every N columns",".xlsx",excel_split("columns"),["every"])
reg("Excel Tools","Remove Duplicate Rows","Dedupe sheet",".xlsx",excel_clean("dedupe"))
reg("Excel Tools","Remove Blank Rows","Clean sheet",".xlsx",excel_clean("blank_rows"))
reg("Excel Tools","Remove Blank Columns","Clean sheet",".xlsx",excel_clean("blank_cols"))
reg("Excel Tools","Sort Excel Data","Sort by column",".xlsx",excel_clean("sort"),["column","descending"])
reg("Excel Tools","Filter Excel Data","Keep matching rows",".xlsx",excel_clean("filter"),["column","contains"])
reg("Excel Tools","Find & Replace (Excel)","Replace cell text",".xlsx",excel_clean("find_replace"),["find","replace"])
reg("Excel Tools","Clean Excel Data","Trim, blanks, duplicates",".xlsx",excel_clean("clean"))
reg("Excel Tools","Remove Extra Spaces (Excel)","Trim cells",".xlsx",excel_clean("trim"))
reg("Excel Tools","Text to Numbers","Convert numeric text",".xlsx",excel_clean("text_to_number"))
reg("Excel Tools","Format Excel Table","Headers, widths, filters, freeze, chart",".xlsx",excel_format,["chart","chart_title"])
reg("Excel Tools","Detect Duplicate Values","Report duplicates",".xlsx",excel_analyze("duplicates"))
reg("Excel Tools","Missing Values Report","Per-column gaps",".xlsx",excel_analyze("missing"))
reg("Excel Tools","Detect Column Headers","Show header row",".xlsx",excel_analyze("headers"))
reg("Excel Tools","Formula Viewer","List all formulas",".xlsx",excel_analyze("formulas"))
reg("Excel Tools","Excel Metadata","Workbook properties",".xlsx",excel_analyze("metadata"))
reg("Excel Tools","Compare Excel Files","Cell differences",".xlsx",excel_compare)
reg("Excel Tools","Formula Assistant","Describe it, get a formula","",formula_help,["describe"])
reg("Image Tools","Images to PDF","JPG/PNG/WEBP/BMP to one PDF","image/*",images_to_pdf,["name","dpi"])
reg("Image Tools","JPG to PNG","Convert format","image/*",image_convert("png"))
reg("Image Tools","PNG to JPG","Convert format","image/*",image_convert("jpg"),["quality"])
reg("Image Tools","Image to WEBP","Convert format","image/*",image_convert("webp"),["quality"])
reg("Image Tools","WEBP to JPG/PNG","Convert format","image/*",image_convert("png"))
reg("Image Tools","Compress Image","Smaller file","image/*",image_edit("compress"),["quality","max_width"])
reg("Image Tools","Resize Image","Width/height","image/*",image_edit("resize"),["width","height"])
reg("Image Tools","Crop Image","x,y,width,height","image/*",image_edit("crop"),["x","y","width","height"])
reg("Image Tools","Rotate Image","Degrees","image/*",image_edit("rotate"),["degrees"])
reg("Image Tools","Flip Image","Mirror","image/*",image_edit("flip"),["direction"])
reg("Image Tools","Remove Background","Plain-background removal","image/*",image_edit("remove_background"),["tolerance"])
reg("Image Tools","Enhance Image","Contrast/sharpness/colour","image/*",image_edit("enhance"),["contrast","sharpness","color"])
reg("Image Tools","Upscale Image","Resolution increase (Lanczos)","image/*",image_edit("upscale"),["scale"])
reg("Image Tools","Watermark Image","Text watermark","image/*",image_edit("watermark"),["text"])
reg("Image Tools","Image Info & Metadata","Format/size/mode","image/*",image_info)
reg("OCR & Extraction","OCR Image to Text","English / Bangla (Tesseract)","image/*",ocr_files,["lang (en, bn, en+bn)"])
reg("OCR & Extraction","OCR PDF to Text","Scanned PDF OCR",".pdf",ocr_files,["lang (en, bn, en+bn)","force"])
reg("OCR & Extraction","OCR to Word","Editable DOCX from scan","image/*,.pdf",ocr_to_docx,["lang (en, bn, en+bn)"])
reg("OCR & Extraction","OCR Table to Excel","Table image to XLSX","image/*,.pdf",ocr_table_xlsx,["lang (en, bn, en+bn)"])
reg("OCR & Extraction","Make PDF Searchable","OCR text layer",".pdf",searchable_pdf,["lang (en, bn, en+bn)"])
reg("Document Comparison","Compare Documents","PDF/Word/Excel/text diff","",compare)
reg("Document Comparison","Compare Excel (cells)","Cell-by-cell",".xlsx",excel_compare)
reg("File Management","ZIP Files","Compress to ZIP","",zip_files,["name"])
reg("File Management","Extract ZIP","Unzip safely",".zip",unzip_files)
reg("File Management","File Info & Duplicates","Type, size, hash, duplicates","",file_info)
reg("Document Creation","Create Word Document","Report with optional table","",create_doc("docx"),["title","body","table (CSV lines)"])
reg("Document Creation","Create Letter","Business letter DOCX","",create_doc("letter"),["title","to","from","date","body"])
reg("Document Creation","Create Excel Sheet","Formatted table + formulas","",create_doc("xlsx"),["title","table (CSV lines)"])
reg("PDF Tools","Sign PDF","Stamp a signature",".pdf",pdf_sign,["signature","page","x","y","size","date"])
reg("PDF Tools","Redact / Blacken PDF","Permanently remove matching text",".pdf",pdf_redact,["find"])
reg("PDF Tools","Remove PDF Metadata","Privacy cleanup",".pdf",pdf_remove_metadata)
reg("PDF Tools","Grayscale PDF","Black & white pages",".pdf",pdf_grayscale,["dpi"])
reg("PDF Tools","Reverse PDF Pages","Last page first",".pdf",pdf_reverse)
reg("PDF Tools","Flatten PDF","Bake forms/annotations",".pdf",pdf_flatten,["dpi"])
reg("Document Creation","Create QR Code","QR code PDF","",qr_create,["text"])
reg("File Management","Generate Password","Strong random password","",password_gen,["length"])
reg("PDF Tools","Crop PDF","Crop page margins",".pdf",pdf_crop,["margin_percent"])
reg("PDF Tools","PDF to Markdown","Notes/LLM-friendly MD",".pdf",pdf_to_markdown)
reg("PDF Tools","AI Summarizer","LLM summary of a document",".pdf,.docx,.txt",ai_text_tool("summarize"),["text"])
reg("PDF Tools","AI Translate","Translate document/text",".pdf,.docx,.txt",ai_text_tool("translate"),["language","text"])
reg("PDF Tools","HTML / Webpage to PDF","URL or HTML file to PDF",".html",html_to_pdf,["url"])
reg("PDF Tools","PDF Form Filler","List & fill form fields",".pdf",pdf_form_fill,["field","value"])
reg("PDF Tools","Alternate & Mix PDFs","Weave pages from files",".pdf",pdf_alternate)
reg("PDF Tools","Split by Bookmarks","Split at outline entries",".pdf",pdf_split_bookmarks)
reg("PDF Tools","Header & Footer","Text on every page",".pdf",pdf_header_footer,["header","footer"])
reg("PDF Tools","Bates Numbering","Legal page stamps",".pdf",pdf_bates,["prefix","start"])
reg("PDF Tools","N-up Layout","2/4 pages per sheet",".pdf",pdf_nup,["per_sheet"])
reg("PDF Tools","Booklet Order","Fold & staple order",".pdf",pdf_booklet)
reg("PDF Tools","Resize Pages","A4/A5/Letter/Legal",".pdf",pdf_resize_pages,["size"])
reg("PDF Tools","Flip PDF Pages","Mirror pages",".pdf",pdf_flip,["direction"])
reg("PDF Tools","Remove Annotations","Clean comments/marks",".pdf",pdf_remove_annotations)
reg("PDF Tools","Remove Blank Pages","Drop empty pages",".pdf",pdf_remove_blank)
reg("PDF Tools","Add Blank Page","Insert empty page",".pdf",pdf_add_blank,["after_page"])
reg("PDF Tools","Overlay PDFs","Lay one PDF over another",".pdf",pdf_overlay)
reg("PDF Tools","Sanitize PDF","Remove risky content",".pdf",pdf_sanitize)
reg("PDF Tools","PDF to Single Page","One tall page",".pdf",pdf_single_page)
reg("PDF Tools","Invert PDF Colors","Dark mode pages",".pdf",pdf_invert)
reg("PDF Tools","PDF Bookmarks","Create outline",".pdf",pdf_bookmarks,["bookmarks (Title: page per line)"])
reg("Document Creation","Create PDF from Text","Simple PDF report","",create_doc("pdf"),["title","body"])

def run_tool(name, files, options):
    tool=TOOLS.get(name)
    if not tool: raise RuntimeError(f"Unknown tool: {name}")
    # normalize option keys: strip parenthetical hints
    opts={}
    for k,v in (options or {}).items():
        key=re.sub(r"\s*\(.*\)\s*$","",k).strip()
        if v not in ("",None): opts[key]=v
    for k in ("every","dpi","degrees","quality","max_width","width","height","x","y","size","column","tolerance"):
        if k in opts:
            try: opts[k]=int(float(opts[k]))
            except Exception: pass
    for k in ("scale","contrast","sharpness","color","margin_cm"):
        if k in opts:
            try: opts[k]=float(opts[k])
            except Exception: pass
    for k in ("descending","keep_header","force","chart"):
        if k in opts: opts[k]=str(opts[k]).lower() in ("1","true","yes","on")
    if "password" in opts and opts.get("password"): pass
    outputs,msg,text=tool["handler"](files,opts)
    db.audit("office_tool",f"{name}: {len(files)} in, {len(outputs)} out")
    return outputs,msg,text
