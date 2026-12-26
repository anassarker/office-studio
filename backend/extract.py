import os, re, hashlib, json, io
from PIL import Image
import db
from matching import normalize

def save_image_bytes(data, filename, product_id=None, source=""):
    h=hashlib.sha256(data).hexdigest()
    existing=db.row("SELECT * FROM product_images WHERE hash=?",(h,))
    if existing:
        if product_id and not existing.get("product_id"):
            db.execute("UPDATE product_images SET product_id=? WHERE id=?",(product_id,existing["id"]))
        return existing
    ext=os.path.splitext(filename)[1].lower() or ".png"
    if ext not in [".png",".jpg",".jpeg",".gif",".bmp",".webp"]: ext=".png"
    iid=db.uid()
    # compress large images (memory + backup size)
    try:
        im=Image.open(io.BytesIO(data)).convert("RGB")
        if max(im.size)>1000: im.thumbnail((1000,1000))
        buf=io.BytesIO(); im.save(buf,"JPEG",quality=82); data=buf.getvalue(); ext=".jpg"
        w,hh=im.size
    except Exception:
        w=hh=0
    path=os.path.join(db.STORAGE,"images",iid+ext)
    open(path,"wb").write(data)
    db.execute("INSERT INTO product_images VALUES(?,?,?,?,?,?,?,?,?)",
        (iid,product_id,filename,path,source,w,hh,h,db.now()))
    return db.row("SELECT * FROM product_images WHERE id=?",(iid,))

_CACHE={"products":None,"aliases":None}
def _cache():
    if _CACHE["products"] is None:
        _CACHE["products"]=db.rows("SELECT * FROM products")
        _CACHE["aliases"]=db.rows("SELECT * FROM product_aliases")
    return _CACHE["products"],_CACHE["aliases"]
def upsert_product(name, description="", specs=None, category="", brand="", model="",
                   manufacturer="", origin="", source="", verified=0, image_id=None):
    name=(name or "").strip()
    if len(name)<3: return None
    norm=normalize(name)
    products,aliases=_cache()
    existing=next((p for p in products if p["normalized"]==norm),None)
    if not existing:
        al=next((a for a in aliases if a["normalized"]==norm),None)
        if al: existing=next((p for p in products if p["id"]==al["product_id"]),None)
    if not existing:
        from matching import best_match
        # only candidates sharing a token (fast)
        toks=set(norm.split())
        cand_list=[p for p in products if toks & set(p["normalized"].split())]
        cand,sc,lv=best_match(name,cand_list,aliases)
        if cand and sc>=0.85: existing=cand
    specs=specs or []
    if existing:
        # never overwrite: fill blanks only, version if new differing info
        changed=False; upd=dict(existing)
        for k,v in [("description",description),("category",category),("brand",brand),
                    ("model",model),("manufacturer",manufacturer),("origin",origin)]:
            if v and not existing.get(k): upd[k]=v; changed=True
        old_specs=db.jload(existing["specs"],[])
        if specs and not old_specs: upd["specs"]=json.dumps(specs); changed=True
        if changed:
            ver=db.row("SELECT COALESCE(MAX(version),0) v FROM product_versions WHERE product_id=?",(existing["id"],))["v"]+1
            db.execute("INSERT INTO product_versions VALUES(?,?,?,?,?,?)",
                (db.uid(),existing["id"],ver,json.dumps(existing),f"Updated from {source}",db.now()))
            db.execute("""UPDATE products SET description=?,category=?,specs=?,brand=?,model=?,
                manufacturer=?,origin=?,updated_at=? WHERE id=?""",
                (upd["description"],upd["category"],upd["specs"] if isinstance(upd["specs"],str) else json.dumps(upd["specs"]),
                 upd["brand"],upd["model"],upd["manufacturer"],upd["origin"],db.now(),existing["id"]))
        if normalize(name)!=existing["normalized"]:
            try:
                db.execute("INSERT INTO product_aliases VALUES(?,?,?,?)",(db.uid(),existing["id"],name,norm))
                _CACHE["aliases"].append({"product_id":existing["id"],"alias":name,"normalized":norm})
            except Exception: pass
        pid=existing["id"]
    else:
        pid=db.uid()
        db.execute("INSERT INTO products VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (pid,name,norm,category,description,json.dumps(specs),manufacturer,brand,model,origin,verified,source,db.now(),db.now()))
        db.execute("INSERT INTO product_versions VALUES(?,?,?,?,?,?)",
            (db.uid(),pid,1,json.dumps({"name":name,"description":description,"specs":specs}),f"Created from {source}",db.now()))
        _CACHE["products"].append({"id":pid,"name":name,"normalized":norm,"category":category,
            "description":description,"specs":json.dumps(specs),"manufacturer":manufacturer,
            "brand":brand,"model":model,"origin":origin})
    if image_id:
        db.execute("UPDATE product_images SET product_id=? WHERE id=? AND (product_id IS NULL OR product_id='')",(pid,image_id))
    return db.row("SELECT * FROM products WHERE id=?",(pid,))

SPEC_RE=re.compile(r"^([^:：]{2,60})[:：]\s*(.+)$")
META={"brand":"brand","model":"model","manufacturer":"manufacturer","country of origin":"origin","origin":"origin","category":"category"}
def parse_specs_lines(lines):
    specs=[]; meta={}
    for ln in lines:
        m=SPEC_RE.match(ln.strip())
        if m:
            k,v=m.group(1).strip(),m.group(2).strip()
            if k.lower() in META: meta[META[k.lower()]]=v
            else: specs.append({"key":k,"value":v})
    return specs,meta

def extract_docx(path, source_name):
    from docx import Document
    doc=Document(path)
    sec=doc.sections[0] if doc.sections else None
    fonts={}; sizes=[]
    for p in doc.paragraphs:
        for r in p.runs:
            if r.font.name: fonts[r.font.name]=fonts.get(r.font.name,0)+1
            if r.font.size: sizes.append(round(r.font.size.pt,1))
    profile={
        "page_width_cm": round(sec.page_width.cm,2) if sec else 21.0,
        "page_height_cm": round(sec.page_height.cm,2) if sec else 29.7,
        "orientation": "landscape" if sec and sec.page_width>sec.page_height else "portrait",
        "margin_cm": round(sec.top_margin.cm,2) if sec else 2.0,
        "font": max(fonts,key=fonts.get) if fonts else "Calibri",
        "body_size": max(set(sizes),key=sizes.count) if sizes else 11,
        "heading_color":"1F4E79","accent_color":"2E75B6","layout":"image-left",
        "header": " ".join(p.text for p in sec.header.paragraphs).strip() if sec else "",
        "footer": " ".join(p.text for p in sec.footer.paragraphs).strip() if sec else "",
        "tables": len(doc.tables), "paragraphs": len(doc.paragraphs),
    }
    # images
    image_ids=[]; rel_image={}
    for rid,rel in doc.part.rels.items():
        if "image" in rel.reltype:
            try:
                img=save_image_bytes(rel.target_part.blob, os.path.basename(rel.target_ref), source=source_name)
                image_ids.append(img["id"]); rel_image[rid]=img["id"]
            except Exception: pass
    def blips(el):
        out=[]
        for b in el.iter():
            if b.tag.endswith("}blip"):
                rid=b.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                if rid in rel_image: out.append(rel_image[rid])
        return out
    # walk body in order: headings start products
    products=[]; current=None; texts=[]
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    body=doc.element.body
    for child in body.iterchildren():
        if child.tag.endswith("}p"):
            p=Paragraph(child,doc); t=p.text.strip()
            if not t:
                for iid in blips(child):
                    if current and not current.get("image_id"): current["image_id"]=iid
                continue
            texts.append(t)
            style=(p.style.name or "").lower() if p.style else ""
            is_heading = style.startswith("heading") or style=="title"
            # heuristic heading: short, bold, title-case, no period
            if not is_heading and len(t)<=90 and not t.endswith(".") and p.runs:
                bold_chars=sum(len(r.text) for r in p.runs if r.bold)
                if bold_chars>=max(3,len(t)*0.6): is_heading=True
                elif re.match(r"^(item\s*)?\d{1,3}[.)\-]\s+\S",t,re.I) and len(t)<=90: is_heading=True
                elif t.isupper() and 3<=len(t)<=70: is_heading=True
            if is_heading and len(t)>=3 and t.lower() not in ("contents","index","catalogue","catalog"):
                if current: products.append(current)
                current={"name":re.sub(r"^(item\s*)?\d{1,3}[.)\-]\s+","",t,flags=re.I),"desc":[],"spec_lines":[],"image_id":None}
            elif current:
                if SPEC_RE.match(t): current["spec_lines"].append(t)
                else: current["desc"].append(t)
            for iid in blips(child):
                if current and not current.get("image_id"): current["image_id"]=iid
        elif child.tag.endswith("}tbl"):
            tbl=Table(child,doc)
            rows=[[c.text.strip() for c in r.cells] for r in tbl.rows]
            for r in rows: texts.append(" | ".join(r))
            # table where each row is an item (tender/catalogue list)
            hdr=[h.lower() for h in rows[0]] if rows else []
            name_col=next((i for i,h in enumerate(hdr)
                if any(k in h for k in ("item name","product name","name of","description of item","item description"))),None)
            if name_col is None and len(hdr)>=3 and any("spec" in h for h in hdr):
                name_col=next((i for i,h in enumerate(hdr) if "name" in h or "item" in h),None)
            if name_col is not None and len(rows)>2:
                if current: products.append(current); current=None
                for ri,r in enumerate(rows[1:],1):
                    if name_col>=len(r) or len(r[name_col])<3: continue
                    if r[name_col].lower() in ("total","grand total"): continue
                    specs=[f"{rows[0][ci]}: {r[ci]}" for ci in range(len(r))
                           if ci!=name_col and ci<len(rows[0]) and r[ci] and rows[0][ci]
                           and not any(k in hdr[ci] for k in ("sl","s/n","no.","qty","quantity","unit","price","rate","amount"))]
                    img=None
                    try:
                        bl=blips(tbl.rows[ri]._tr)
                        if bl: img=bl[0]
                    except Exception: pass
                    products.append({"name":r[name_col][:120],"desc":[],"spec_lines":specs,"image_id":img})
                continue
            for iid in blips(child):
                if current and not current.get("image_id"): current["image_id"]=iid
            if current:
                for r in rows:
                    if len(r)>=2 and r[0] and r[1] and r[0].lower() not in ("specification","parameter","item","feature"):
                        current["spec_lines"].append(f"{r[0]}: {r[1]}")
                    elif len(r)==1 and r[0]: current["desc"].append(r[0])
    if current: products.append(current)
    # fallback: no headings -> whole doc as one product named from first line
    if not products and texts:
        products=[{"name":texts[0][:80],"desc":texts[1:6],"spec_lines":[]}]
    saved=[]
    with db.transaction():
     for i,pr in enumerate(products):
         specs,meta=parse_specs_lines(pr["spec_lines"])
         desc=" ".join(pr["desc"])[:3000]
         # skip cover-ish first entry with no desc/specs when others exist
         if i==0 and len(products)>1 and not desc and not specs: continue
         p=upsert_product(pr["name"],desc,specs,source=source_name,
                          image_id=pr.get("image_id"),**meta)
         if p: saved.append(p)
    profile["products_detected"]=len(saved); profile["images_extracted"]=len(image_ids)
    profile["avg_desc_words"]= int(sum(len((p['description'] or '').split()) for p in saved)/max(1,len(saved)))
    return profile,"\n".join(texts)[:200000],saved

def extract_pdf(path, source_name):
    import fitz
    doc=fitz.open(path); texts=[]; image_ids=[]; fonts={}
    page=doc[0] if len(doc) else None
    for pg in doc:
        texts.append(pg.get_text())
        for f in pg.get_fonts():
            if len(f)>3 and f[3]: fonts[f[3]]=fonts.get(f[3],0)+1
        for img in pg.get_images(full=True):
            try:
                pix=fitz.Pixmap(doc,img[0])
                if pix.n>4: pix=fitz.Pixmap(fitz.csRGB,pix)
                rec=save_image_bytes(pix.tobytes("png"),f"page-image-{img[0]}.png",source=source_name)
                image_ids.append(rec["id"])
            except Exception: pass
    full="\n".join(texts)
    profile={"page_width_cm":round(page.rect.width/28.35,2) if page else 21,
             "page_height_cm":round(page.rect.height/28.35,2) if page else 29.7,
             "orientation":"landscape" if page and page.rect.width>page.rect.height else "portrait",
             "margin_cm":2.0,"font":(max(fonts,key=fonts.get).split("+")[-1] if fonts else "Calibri"),
             "body_size":11,"heading_color":"1F4E79","accent_color":"2E75B6","layout":"image-top",
             "header":"","footer":"","pages":len(doc),"images_extracted":len(image_ids)}
    saved=products_from_text(full,source_name,image_ids)
    profile["products_detected"]=len(saved)
    return profile,full[:200000],saved

def products_from_text(full, source_name, image_ids=None):
    image_ids=image_ids or []
    lines=[l.strip() for l in full.splitlines() if l.strip()]
    products=[]; current=None
    for ln in lines:
        is_head = 3<=len(ln)<=70 and not ln.endswith((".",",",";")) and (ln.istitle() or ln.isupper()) \
                  and not SPEC_RE.match(ln) and len(ln.split())<=8
        if is_head:
            if current: products.append(current)
            current={"name":ln.title() if ln.isupper() else ln,"desc":[],"spec_lines":[]}
        elif current:
            if SPEC_RE.match(ln): current["spec_lines"].append(ln)
            else: current["desc"].append(ln)
    if current: products.append(current)
    saved=[]
    with db.transaction():
     for i,pr in enumerate(products):
         if not pr["desc"] and not pr["spec_lines"]: continue
         specs,meta=parse_specs_lines(pr["spec_lines"])
         p=upsert_product(pr["name"]," ".join(pr["desc"])[:3000],specs,source=source_name,
                          image_id=pr.get("image_id"),**meta)
         if p: saved.append(p)
     return saved

def extract_image(path, source_name):
    text=""; ocr="unavailable"
    try:
        import pytesseract
        text=pytesseract.image_to_string(Image.open(path)); ocr="pytesseract"
    except Exception:
        pass
    data=open(path,"rb").read()
    img=save_image_bytes(data,os.path.basename(path),source=source_name)
    profile={"page_width_cm":21,"page_height_cm":29.7,"orientation":"portrait","margin_cm":2,
             "font":"Calibri","body_size":11,"heading_color":"1F4E79","accent_color":"2E75B6",
             "layout":"image-top","header":"","footer":"","ocr":ocr,"images_extracted":1}
    saved=products_from_text(text,source_name,[img["id"]]) if text.strip() else []
    profile["products_detected"]=len(saved)
    if not text.strip():
        profile["note"]="Image stored in Image Library. OCR text not available (install Tesseract + pytesseract for scanned pages); assign the image to a product manually."
    return profile,text,saved
