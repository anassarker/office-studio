import os, json, re, shutil, zipfile, hashlib, threading
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
import db, extract, office, cloud_store
from matching import normalize, best_match, score, level
from docx_gen import generate, TEMPLATES
import ai_provider

db.init()
app=FastAPI(title="Office Studio")
BASE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MAX_MB=100
ALLOWED_REF={".docx",".doc",".pdf",".jpg",".jpeg",".png",".txt"}
def safe_name(n): return re.sub(r"[^\w.\- ]","_",os.path.basename(n or "file"))
async def save_upload(up, folder):
    data=await up.read()
    if len(data)>MAX_MB*1024*1024: raise HTTPException(413,f"File exceeds {MAX_MB} MB limit")
    name=safe_name(up.filename); path=os.path.join(db.STORAGE,folder,f"{db.uid()}_{name}")
    open(path,"wb").write(data); return path,name,len(data)

@app.on_event("startup")
def _cloud_restore():
    def run():
        try:
            cloud_store.init(); cloud_store.pull()
        except Exception: pass
    threading.Thread(target=run,daemon=True).start()
@app.get("/health")
def health(): return {"ok":True,"app":"Office Studio","version":"1.0.1"}
@app.get("/api/dashboard")
def dashboard():
    def c(sql): return db.row(sql)["c"]
    storage=sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(db.STORAGE) for f in fs)
    return {"references":c("SELECT COUNT(*) c FROM reference_catalogues"),
      "products":c("SELECT COUNT(*) c FROM products"),
      "projects":c("SELECT COUNT(*) c FROM projects"),
      "generated":c("SELECT COUNT(*) c FROM generated_documents"),
      "images":c("SELECT COUNT(*) c FROM product_images"),
      "pending_review":c("SELECT COUNT(*) c FROM products WHERE verified=0"),
      "storage_bytes":storage,
      "recent_projects":db.rows("SELECT * FROM projects ORDER BY created_at DESC LIMIT 5"),
      "recent_products":db.rows("SELECT id,name,category,verified,created_at FROM products ORDER BY created_at DESC LIMIT 8"),
      "recent_references":db.rows("SELECT id,name,product_count,created_at FROM reference_catalogues ORDER BY created_at DESC LIMIT 5")}

# ---------- Reference catalogues ----------
def _job_set(job_id,status,result=None):
    db.execute("UPDATE jobs SET status=?,result=? WHERE id=?",
        (status,json.dumps(result) if result else None,job_id))
def _process_ref(job_id,path,name,size,ext):
    _job_set(job_id,"processing")
    try:
        if ext==".docx": profile,text,saved=extract.extract_docx(path,name)
        elif ext==".pdf": profile,text,saved=extract.extract_pdf(path,name)
        elif ext in (".jpg",".jpeg",".png"): profile,text,saved=extract.extract_image(path,name)
        elif ext==".doc":
            converted=office.libreoffice_convert(path,"docx")
            profile,text,saved=extract.extract_docx(converted,name)
            profile["note"]="Legacy DOC converted via LibreOffice for analysis; original preserved."
        else:
            text=open(path,encoding="utf-8",errors="ignore").read()
            saved=extract.products_from_text(text,name)
            profile={"font":"Calibri","layout":"image-left","heading_color":"1F4E79","accent_color":"2E75B6","products_detected":len(saved)}
        rid=db.uid()
        db.execute("INSERT INTO reference_catalogues VALUES(?,?,?,?,?,?,?,?,?,?)",
            (rid,os.path.splitext(name)[0],name,path,ext,size,json.dumps(profile),text,len(saved),db.now()))
        db.audit("reference_upload",name)
        threading.Thread(target=lambda: cloud_store.push(),daemon=True).start()
        _job_set(job_id,"done",{"id":rid,"file":name,
            "products_detected":len(saved),"product_names":[p["name"] for p in saved]})
    except Exception as e:
        _job_set(job_id,"error",{"file":name,"error":str(e)})
@app.post("/api/references/upload")
async def upload_refs(files:list[UploadFile]=File(...)):
    jobs=[]
    for up in files:
        ext=os.path.splitext(up.filename or "")[1].lower()
        if ext not in ALLOWED_REF:
            jobs.append({"file":up.filename,"status":"error","result":{"file":up.filename,"error":f"Unsupported type {ext}"}}); continue
        path,name,size=await save_upload(up,"references")
        job_id=db.uid()
        db.execute("INSERT INTO jobs VALUES(?,?,?,?,?)",(job_id,name,"queued",None,db.now()))
        threading.Thread(target=_process_ref,args=(job_id,path,name,size,ext),daemon=True).start()
        jobs.append({"id":job_id,"file":name,"status":"queued","result":None})
    return {"jobs":jobs}
@app.get("/api/jobs/{job_id}")
def job_status(job_id:str):
    j=db.row("SELECT * FROM jobs WHERE id=?",(job_id,))
    if not j: raise HTTPException(404,"Job not found — upload again")
    j["result"]=db.jload(j["result"],None); return j
@app.get("/api/references")
def list_refs():
    out=[]
    for r in db.rows("SELECT id,name,filename,file_type,size,style_profile,product_count,created_at FROM reference_catalogues ORDER BY created_at DESC"):
        r["style_profile"]=db.jload(r["style_profile"],{}); out.append(r)
    return out
@app.delete("/api/references/{rid}")
def del_ref(rid:str):
    r=db.row("SELECT * FROM reference_catalogues WHERE id=?",(rid,))
    if not r: raise HTTPException(404,"Not found")
    db.execute("DELETE FROM reference_catalogues WHERE id=?",(rid,))
    return {"deleted":rid,"note":"Products already learned remain in the Product Library."}

# ---------- Products ----------
@app.get("/api/products")
def list_products(q:str="",category:str="",brand:str="",verified:str=""):
    sql="SELECT * FROM products WHERE 1=1"; args=[]
    if q: sql+=" AND (name LIKE ? OR description LIKE ?)"; args+=[f"%{q}%",f"%{q}%"]
    if category: sql+=" AND category=?"; args.append(category)
    if brand: sql+=" AND brand=?"; args.append(brand)
    if verified!="": sql+=" AND verified=?"; args.append(int(verified))
    sql+=" ORDER BY updated_at DESC LIMIT 500"
    out=[]
    for p in db.rows(sql,tuple(args)):
        p["specs"]=db.jload(p["specs"],[])
        p["aliases"]=[a["alias"] for a in db.rows("SELECT alias FROM product_aliases WHERE product_id=?",(p["id"],))]
        p["images"]=db.rows("SELECT id,filename,width,height FROM product_images WHERE product_id=?",(p["id"],))
        p["catalogues"]=db.rows("""SELECT pr.id,pr.name FROM catalogue_products cp JOIN projects pr ON pr.id=cp.project_id WHERE cp.product_id=?""",(p["id"],))
        out.append(p)
    return out
class ProductIn(BaseModel):
    name:str; category:str=""; description:str=""; specs:list=[]; brand:str=""; model:str=""
    manufacturer:str=""; origin:str=""; verified:int=0; aliases:list=[]
@app.post("/api/products")
def create_product(p:ProductIn):
    rec=extract.upsert_product(p.name,p.description,p.specs,p.category,p.brand,p.model,p.manufacturer,p.origin,"manual",p.verified)
    for al in p.aliases:
        try: db.execute("INSERT INTO product_aliases VALUES(?,?,?,?)",(db.uid(),rec["id"],al,normalize(al)))
        except Exception: pass
    return rec
@app.put("/api/products/{pid}")
def update_product(pid:str,p:ProductIn):
    old=db.row("SELECT * FROM products WHERE id=?",(pid,))
    if not old: raise HTTPException(404,"Not found")
    ver=db.row("SELECT COALESCE(MAX(version),0) v FROM product_versions WHERE product_id=?",(pid,))["v"]+1
    db.execute("INSERT INTO product_versions VALUES(?,?,?,?,?,?)",(db.uid(),pid,ver,json.dumps(old),"Manual edit",db.now()))
    db.execute("""UPDATE products SET name=?,normalized=?,category=?,description=?,specs=?,brand=?,model=?,
        manufacturer=?,origin=?,verified=?,updated_at=? WHERE id=?""",
        (p.name,normalize(p.name),p.category,p.description,json.dumps(p.specs),p.brand,p.model,
         p.manufacturer,p.origin,p.verified,db.now(),pid))
    return db.row("SELECT * FROM products WHERE id=?",(pid,))
@app.delete("/api/products/{pid}")
def delete_product(pid:str):
    db.execute("DELETE FROM products WHERE id=?",(pid,)); return {"deleted":pid}
@app.get("/api/products/{pid}/versions")
def product_versions(pid:str):
    return db.rows("SELECT * FROM product_versions WHERE product_id=? ORDER BY version DESC",(pid,))
@app.post("/api/products/{pid}/image")
async def product_image(pid:str,file:UploadFile=File(...)):
    path,name,size=await save_upload(file,"images")
    img=extract.save_image_bytes(open(path,"rb").read(),name,product_id=pid,source="upload")
    return img
@app.get("/api/images")
def list_images():
    return db.rows("""SELECT pi.*,p.name product_name FROM product_images pi
        LEFT JOIN products p ON p.id=pi.product_id ORDER BY pi.created_at DESC LIMIT 500""")
@app.post("/api/images/upload")
async def upload_image(file:UploadFile=File(...)):
    path,name,size=await save_upload(file,"images")
    return extract.save_image_bytes(open(path,"rb").read(),name,source="upload")
@app.delete("/api/images/{iid}")
def del_image(iid:str):
    db.execute("DELETE FROM product_images WHERE id=?",(iid,)); return {"deleted":iid}
@app.get("/api/images/{iid}/file")
def image_file(iid:str):
    r=db.row("SELECT * FROM product_images WHERE id=?",(iid,))
    if not r or not os.path.exists(r["stored_path"]): raise HTTPException(404,"Image not found")
    return FileResponse(r["stored_path"])

# ---------- Excel import ----------
FIELD_HINTS={"name":["item","product","name","description","particular","equipment"],
 "quantity":["qty","quantity","nos","pcs","demand"],"unit":["unit","uom"],
 "specs":["spec","technical","parameter"],"brand":["brand","manufacturer","make","company"],
 "model":["model"],"category":["category","type","group"],"origin":["origin","country"]}
def detect_mapping(headers):
    mapping={}
    for i,h in enumerate(headers):
        hl=str(h or "").lower()
        for field,hints in FIELD_HINTS.items():
            if field not in mapping and any(x in hl for x in hints): mapping[field]=i
    if "name" not in mapping and headers: mapping["name"]=0
    return mapping
def find_header_row(rows):
    best,best_score=0,-1
    hints=sum(FIELD_HINTS.values(),[])+["sl","mrp","price","rate","amount","total"]
    for i,r in enumerate(rows[:8]):
        filled=sum(1 for v in r if str(v).strip())
        score=sum(1 for v in r if any(h in str(v).lower() for h in hints))*10+filled
        if score>best_score: best,best_score=i,score
    return best
@app.post("/api/excel/preview")
async def excel_preview(file:UploadFile=File(...)):
    path,name,size=await save_upload(file,"excel")
    from openpyxl import load_workbook
    try: wb=load_workbook(path,data_only=True)
    except Exception as e: raise HTTPException(400,f"Cannot read Excel: {e}")
    sheets={}
    for ws in wb.worksheets:
        rows=[[("" if c.value is None else str(c.value)) for c in row] for row in ws.iter_rows()]
        rows=[r for r in rows if any(v.strip() for v in r)]
        # header = first row with >=1 text cell that matches hints or first row
        header_idx=find_header_row(rows)
        headers=rows[header_idx] if rows else []
        sheets[ws.title]={"headers":headers,"header_row":header_idx,
            "suggested_mapping":detect_mapping(headers),
            "rows":rows[header_idx+1:header_idx+201],"total_rows":max(0,len(rows)-header_idx-1)}
    return {"excel_path":path,"filename":name,"sheets":sheets}

class ProjectCreate(BaseModel):
    name:str; excel_path:str=""; filename:str=""; sheet:str=""; mapping:dict={}
    reference_id:str=""; template:str="classic"; manual_items:list=[]; extra_excels:list=[]; group_by_sheet:bool=False
@app.post("/api/projects")
def create_project(req:ProjectCreate):
    pid=db.uid()
    db.execute("INSERT INTO projects VALUES(?,?,?,?,?,?,?,?,?)",
        (pid,req.name,req.reference_id or None,req.template,req.filename,req.excel_path,"draft",db.now(),db.now()))
    items=[]
    if req.manual_items:
        items=req.manual_items
    elif req.excel_path or req.extra_excels:
      sources=([{"excel_path":req.excel_path,"sheet":req.sheet,"mapping":req.mapping,"group":req.group_by_sheet}] if req.excel_path else [])+list(req.extra_excels)
      seen=set()
      for src in sources:
        if not src.get("excel_path") or not os.path.exists(src["excel_path"]): continue
        from openpyxl import load_workbook
        wb=load_workbook(src["excel_path"],data_only=True)
        ws=wb[src["sheet"]] if src.get("sheet") in wb.sheetnames else wb.active
        rows=[[("" if c.value is None else str(c.value).strip()) for c in row] for row in ws.iter_rows()]
        rows=[r for r in rows if any(r)]
        hi=find_header_row(rows)
        headers=rows[hi] if rows else []
        start=hi+1
        m=src.get("mapping") or detect_mapping(headers)
        for r in rows[start:]:
            def get(f):
                i=m.get(f); return r[i].strip() if i is not None and i<len(r) else ""
            nm=get("name")
            if not nm: continue
            specs=[]
            if get("specs"):
                for part in re.split(r"[;\n]",get("specs")):
                    mm=re.match(r"([^:]{2,60}):\s*(.+)",part.strip())
                    if mm: specs.append({"key":mm.group(1).strip(),"value":mm.group(2).strip()})
                    elif part.strip(): specs.append({"key":"Specification","value":part.strip()})
            items.append({"name":nm,"quantity":get("quantity"),"unit":get("unit"),
                "category":get("category") or (src.get("sheet","") if src.get("group") else ""),"brand":get("brand"),"model":get("model"),
                "origin":get("origin"),"specs":specs,
                "duplicate":normalize(nm) in seen})
            seen.add(normalize(nm))
    products=db.rows("SELECT * FROM products"); aliases=db.rows("SELECT * FROM product_aliases")
    for pos,it in enumerate(items):
        match,sc,lv=best_match(it["name"],products,aliases)
        desc=it.get("description",""); specs=it.get("specs",[]); img=None
        brand,model,cat,man,org=it.get("brand",""),it.get("model",""),it.get("category",""),it.get("manufacturer",""),it.get("origin","")
        if match and lv in ("exact","strong","possible"):
            desc=desc or match["description"]; specs=specs or db.jload(match["specs"],[])
            brand=brand or match["brand"]; model=model or match["model"]; cat=cat or match["category"]
            man=man or match["manufacturer"]; org=org or match["origin"]
            im=db.row("SELECT id FROM product_images WHERE product_id=? LIMIT 1",(match["id"],))
            img=im["id"] if im else None
        if not img and match:  # similar item -> reuse its saved image
            im=db.row("SELECT id FROM product_images WHERE product_id=? LIMIT 1",(match["id"],))
            img=im["id"] if im else None
        needs=0 if (lv=="exact" and desc and specs) else 1
        db.execute("INSERT INTO project_items VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (db.uid(),pid,pos,it["name"],it.get("quantity",""),it.get("unit",""),cat,desc,json.dumps(specs),
             brand,model,man,org,img,match["id"] if match else None,lv,sc,needs))
    db.audit("project_create",req.name)
    return get_project(pid)
@app.get("/api/projects")
def list_projects():
    out=[]
    for p in db.rows("SELECT * FROM projects ORDER BY created_at DESC"):
        p["item_count"]=db.row("SELECT COUNT(*) c FROM project_items WHERE project_id=?",(p["id"],))["c"]
        p["documents"]=db.rows("SELECT id,filename,created_at FROM generated_documents WHERE project_id=? ORDER BY created_at DESC",(p["id"],))
        out.append(p)
    return out
@app.get("/api/projects/{pid}")
def get_project(pid:str):
    p=db.row("SELECT * FROM projects WHERE id=?",(pid,))
    if not p: raise HTTPException(404,"Project not found")
    items=[]
    for it in db.rows("SELECT * FROM project_items WHERE project_id=? ORDER BY position",(pid,)):
        it["specs"]=db.jload(it["specs"],[]); items.append(it)
    p["items"]=items
    p["documents"]=db.rows("SELECT * FROM generated_documents WHERE project_id=? ORDER BY created_at DESC",(pid,))
    for d in p["documents"]: d["qa"]=db.jload(d["qa"],{})
    return p
@app.delete("/api/projects/{pid}")
def delete_project(pid:str):
    db.execute("DELETE FROM projects WHERE id=?",(pid,))
    return {"deleted":pid,"note":"Product Library records were not deleted."}
@app.post("/api/projects/{pid}/duplicate")
def duplicate_project(pid:str):
    p=get_project(pid); nid=db.uid()
    db.execute("INSERT INTO projects VALUES(?,?,?,?,?,?,?,?,?)",
        (nid,p["name"]+" (copy)",p["reference_id"],p["template"],p["excel_filename"],p["excel_path"],"draft",db.now(),db.now()))
    for it in p["items"]:
        db.execute("INSERT INTO project_items VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (db.uid(),nid,it["position"],it["name"],it["quantity"],it["unit"],it["category"],it["description"],
             json.dumps(it["specs"]),it["brand"],it["model"],it["manufacturer"],it["origin"],it["image_id"],
             it["matched_product_id"],it["match_level"],it["match_score"],it["needs_review"]))
    return get_project(nid)
class ProjectUpdate(BaseModel):
    name:str=""; template:str=""; reference_id:str=""
@app.put("/api/projects/{pid}")
def update_project(pid:str,u:ProjectUpdate):
    p=db.row("SELECT * FROM projects WHERE id=?",(pid,))
    if not p: raise HTTPException(404,"Not found")
    db.execute("UPDATE projects SET name=?,template=?,reference_id=?,updated_at=? WHERE id=?",
        (u.name or p["name"],u.template or p["template"],u.reference_id or p["reference_id"],db.now(),pid))
    return get_project(pid)
class ItemIn(BaseModel):
    name:str=""; quantity:str=""; unit:str=""; category:str=""; description:str=""; specs:list=[]
    brand:str=""; model:str=""; manufacturer:str=""; origin:str=""; image_id:str=""
@app.put("/api/projects/{pid}/items/{iid}")
def update_item(pid:str,iid:str,it:ItemIn):
    db.execute("""UPDATE project_items SET name=?,quantity=?,unit=?,category=?,description=?,specs=?,
        brand=?,model=?,manufacturer=?,origin=?,image_id=?,needs_review=0 WHERE id=? AND project_id=?""",
        (it.name,it.quantity,it.unit,it.category,it.description,json.dumps(it.specs),it.brand,it.model,
         it.manufacturer,it.origin,it.image_id or None,iid,pid))
    return get_project(pid)
@app.post("/api/projects/{pid}/items")
def add_item(pid:str,it:ItemIn):
    pos=db.row("SELECT COALESCE(MAX(position),-1)+1 p FROM project_items WHERE project_id=?",(pid,))["p"]
    db.execute("INSERT INTO project_items VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (db.uid(),pid,pos,it.name,it.quantity,it.unit,it.category,it.description,json.dumps(it.specs),
         it.brand,it.model,it.manufacturer,it.origin,it.image_id or None,None,"none",0,1))
    return get_project(pid)
@app.delete("/api/projects/{pid}/items/{iid}")
def del_item(pid:str,iid:str):
    db.execute("DELETE FROM project_items WHERE id=? AND project_id=?",(iid,pid)); return get_project(pid)
class OrderIn(BaseModel): item_ids:list
@app.post("/api/projects/{pid}/reorder")
def reorder(pid:str,o:OrderIn):
    for i,iid in enumerate(o.item_ids):
        db.execute("UPDATE project_items SET position=? WHERE id=? AND project_id=?",(i,iid,pid))
    return get_project(pid)
@app.post("/api/projects/{pid}/items/{iid}/describe")
def describe_item(pid:str,iid:str):
    it=db.row("SELECT * FROM project_items WHERE id=?",(iid,))
    if not it: raise HTTPException(404,"Item not found")
    text,src=ai_provider.describe(it["name"],it["category"],db.jload(it["specs"],[]),it["brand"],it["model"])
    db.execute("UPDATE project_items SET description=? WHERE id=?",(text,iid))
    return {"description":text,"source":src}
@app.post("/api/projects/{pid}/items/{iid}/ai-improve")
def ai_improve(pid:str,iid:str):
    it=db.row("SELECT * FROM project_items WHERE id=?",(iid,))
    if not it: raise HTTPException(404,"Item not found")
    text,src=ai_provider.describe(it["name"],it["category"],db.jload(it["specs"],[]),it["brand"],it["model"])
    cat_text,cat_src=ai_provider.call_ai(
        f"Give only a short 2-4 word product category for: {it['name']}. Reply with the category only, nothing else.")
    category=(cat_text or it["category"] or "").strip().splitlines()[0][:60] if cat_text else it["category"]
    db.execute("UPDATE project_items SET description=?,category=? WHERE id=?",(text,category,iid))
    return {"description":text,"category":category,"source":src}

@app.post("/api/projects/{pid}/generate")
def generate_catalogue(pid:str):
    p=get_project(pid)
    profile=None
    if p.get("reference_id"):
        ref=db.row("SELECT * FROM reference_catalogues WHERE id=?",(p["reference_id"],))
        if ref: profile=db.jload(ref["style_profile"],{})
    fname=re.sub(r"[^\w\- ]","_",p["name"])+".docx"
    out=os.path.join(db.STORAGE,"generated",f"{db.uid()}_{fname}")
    qa=generate(p,p["items"],profile,out)
    did=db.uid()
    db.execute("INSERT INTO generated_documents VALUES(?,?,?,?,?,?)",(did,pid,fname,out,json.dumps(qa),db.now()))
    db.execute("UPDATE projects SET status='generated',updated_at=? WHERE id=?",(db.now(),pid))
    db.audit("catalogue_generated",p["name"])
    return {"document_id":did,"filename":fname,"qa":qa,
            "download":f"/api/documents/{did}/download"}
@app.get("/api/generated")
def list_generated():
    return db.rows("""SELECT g.id,g.filename,g.created_at,g.qa,p.name project_name,p.status
      FROM generated_documents g LEFT JOIN projects p ON p.id=g.project_id
      ORDER BY g.created_at DESC""")
@app.get("/api/documents/{did}/download")
def download_doc(did:str):
    d=db.row("SELECT * FROM generated_documents WHERE id=?",(did,))
    if not d or not os.path.exists(d["stored_path"]): raise HTTPException(404,"Document not found")
    return FileResponse(d["stored_path"],filename=d["filename"])
@app.post("/api/projects/{pid}/save-to-library")
def save_to_library(pid:str):
    p=get_project(pid); saved=[]
    for it in p["items"]:
        rec=extract.upsert_product(it["name"],it["description"],it["specs"],it["category"],it["brand"],
            it["model"],it["manufacturer"],it["origin"],f"catalogue:{p['name']}",verified=1,image_id=it.get("image_id"))
        if rec:
            saved.append(rec["name"])
            try: db.execute("INSERT INTO catalogue_products VALUES(?,?,?)",(db.uid(),pid,rec["id"]))
            except Exception: pass
    return {"saved":saved,"count":len(saved)}

@app.get("/api/online/search")
def online_search(q:str):
    """Online product lookup: Wikipedia + DuckDuckGo instant answers + Openverse CC images.
    Results are shown with sources for user review — nothing is auto-applied or fabricated."""
    import urllib.request, urllib.parse
    def get(url):
        req=urllib.request.Request(url,headers={"User-Agent":"OfficeStudio/1.0 (catalogue maker)"})
        with urllib.request.urlopen(req,timeout=15) as r: return json.loads(r.read())
    out={"query":q,"summaries":[],"images":[],"links":[]}
    try:
        d=get("https://en.wikipedia.org/w/api.php?action=query&list=search&format=json&srlimit=5&srsearch="+urllib.parse.quote(q))
        for hit in d.get("query",{}).get("search",[]):
            title=hit["title"]
            try:
                sm=get("https://en.wikipedia.org/api/rest_v1/page/summary/"+urllib.parse.quote(title))
                if sm.get("extract"):
                    out["summaries"].append({"title":title,"text":sm["extract"][:1200],
                        "source":sm.get("content_urls",{}).get("desktop",{}).get("page","")})
                    if sm.get("thumbnail",{}).get("source"):
                        out["images"].append({"url":sm["thumbnail"]["source"],"title":title,"source":"Wikipedia","license":"see source page"})
            except Exception: pass
    except Exception as e: out["wikipedia_error"]=str(e)
    try:
        d=get("https://api.duckduckgo.com/?format=json&no_html=1&q="+urllib.parse.quote(q))
        if d.get("AbstractText"):
            out["summaries"].insert(0,{"title":d.get("Heading",q),"text":d["AbstractText"][:1200],"source":d.get("AbstractURL","")})
        for t in (d.get("RelatedTopics") or [])[:6]:
            if isinstance(t,dict) and t.get("FirstURL"):
                out["links"].append({"title":t.get("Text","")[:120],"url":t["FirstURL"]})
    except Exception: pass
    try:
        d=get("https://api.openverse.org/v1/images/?page_size=8&q="+urllib.parse.quote(q))
        for im in d.get("results",[]):
            if im.get("url"):
                out["images"].append({"url":im["url"],"title":im.get("title",""),
                    "source":im.get("foreign_landing_url",""),"license":im.get("license","")})
    except Exception: pass
    out["note"]="Online results are for review only. Verify specifications from the manufacturer before publishing; images show their licence/source."
    return out

class OnlineImageIn(BaseModel):
    url:str; name:str=""
@app.post("/api/online/save-image")
def online_save_image(req:OnlineImageIn):
    import urllib.request
    r=urllib.request.Request(req.url,headers={"User-Agent":"OfficeStudio/1.0"})
    with urllib.request.urlopen(r,timeout=30) as resp: data=resp.read()
    if len(data)>20*1024*1024: raise HTTPException(413,"Image too large")
    return extract.save_image_bytes(data, req.name or "online-image.jpg", source="online:"+req.url[:200])

@app.get("/api/templates")
def templates():
    refs=[{"id":r["id"],"name":"Reference: "+r["name"],"profile":db.jload(r["style_profile"],{})}
          for r in db.rows("SELECT * FROM reference_catalogues ORDER BY created_at DESC")]
    return {"builtin":[{"id":k,**v} for k,v in TEMPLATES.items()],"references":refs}

# ---------- AI settings ----------
@app.get("/api/ai")
def get_ai():
    cfg=db.row("SELECT provider,base_url,model,enabled,(api_key!='') has_key FROM ai_config WHERE id=1")
    return cfg
class AIIn(BaseModel):
    provider:str="local"; base_url:str=""; model:str=""; api_key:str=""; enabled:int=0
@app.put("/api/ai")
def put_ai(a:AIIn):
    old=db.row("SELECT * FROM ai_config WHERE id=1")
    key=a.api_key if a.api_key else old["api_key"]
    db.execute("UPDATE ai_config SET provider=?,base_url=?,model=?,api_key=?,enabled=? WHERE id=1",
        (a.provider,a.base_url,a.model,key,a.enabled))
    return get_ai()
@app.post("/api/ai/test")
def test_ai():
    text,src=ai_provider.call_ai("Reply with exactly: OK")
    return {"ok":text is not None,"response":text,"detail":src}

@app.post("/api/backup")
def backup():
    path=os.path.join(db.STORAGE,"backups",f"backup_{db.now()[:10]}_{db.uid()}.zip")
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        z.write(db.DB_PATH,"catalogue.db")
        for root,_,files in os.walk(db.STORAGE):
            for f in files:
                full=os.path.join(root,f)
                if full!=path: z.write(full,os.path.relpath(full,db.DATA))
    return FileResponse(path,filename=os.path.basename(path))

@app.post("/api/sample-data")
def sample_data():
    samples=[
     ("Multipara Monitor","Patient Monitoring","Multi-parameter patient monitor for continuous monitoring of ECG, SpO2, NIBP, respiration and temperature in ICU, CCU and emergency care.",
      [{"key":"Display","value":"12.1 inch TFT"},{"key":"Parameters","value":"ECG, SpO2, NIBP, RESP, TEMP"},{"key":"Battery","value":"Rechargeable, up to 4 hours"}]),
     ("Infusion Pump","Infusion Therapy","Volumetric infusion pump for accurate, controlled delivery of IV fluids and medication.",
      [{"key":"Flow Rate","value":"0.1–1200 ml/h"},{"key":"Accuracy","value":"±5%"},{"key":"Alarms","value":"Occlusion, air-in-line, door open"}]),
     ("Syringe Pump","Infusion Therapy","Syringe pump for precise low-volume drug delivery in critical care and neonatal units.",
      [{"key":"Syringe Sizes","value":"10/20/30/50 ml"},{"key":"Flow Rate","value":"0.1–1500 ml/h"}]),
     ("Ventilator","Respiratory Care","ICU ventilator supporting invasive and non-invasive ventilation modes for adult and paediatric patients.",
      [{"key":"Modes","value":"VCV, PCV, SIMV, CPAP"},{"key":"Tidal Volume","value":"20–2000 ml"}]),
     ("ICU Bed","Hospital Furniture","Electric ICU bed with height, backrest and knee-rest adjustment and side rails.",
      [{"key":"Functions","value":"5-function electric"},{"key":"Safe Working Load","value":"250 kg"}]),
     ("Suction Machine","Respiratory Care","Portable suction machine for airway clearance in wards, OT and emergency.",
      [{"key":"Vacuum","value":"-80 kPa max"},{"key":"Jar Capacity","value":"1000 ml"}]),
    ]
    for name,cat,desc,specs in samples:
        extract.upsert_product(name,desc,specs,cat,source="sample",verified=1)
    try: db.execute("INSERT INTO product_aliases VALUES(?,?,?,?)",
        (db.uid(),db.row("SELECT id FROM products WHERE normalized=?",(normalize("Multipara Monitor"),))["id"],
         "Multi Parameter Patient Monitor",normalize("Multi Parameter Patient Monitor")))
    except Exception: pass
    return {"added":len(samples)}

# ---------- Office Tools ----------
@app.get("/api/office/tools")
def office_tools():
    return [{"category":t["category"],"name":t["name"],"description":t["description"],
             "accept":t["accept"],"options":t["options"]} for t in office.TOOLS.values()]
@app.post("/api/office/run")
async def office_run(tool:str=Form(...),options:str=Form("{}"),files:list[UploadFile]=File(default=[])):
    paths=[]
    for up in files:
        if up.filename:
            p,n,s=await save_upload(up,"generated"); paths.append(p)
    try:
        opts=json.loads(options or "{}")
    except Exception: opts={}
    # batch: run per-file for single-file tools when many files, collect failures honestly
    try:
        outputs,msg,text=office.run_tool(tool,paths,opts)
        return {"ok":True,"message":msg,"text":text,
                "outputs":[{"filename":os.path.basename(o),"download":f"/api/office/download?path={os.path.basename(o)}"} for o in outputs]}
    except Exception as e:
        return JSONResponse({"ok":False,"error":str(e)},status_code=400)
@app.get("/api/office/download")
def office_download(path:str):
    full=os.path.join(db.STORAGE,"generated",os.path.basename(path))
    if not os.path.exists(full): raise HTTPException(404,"File not found (may have been cleaned)")
    return FileResponse(full,filename=os.path.basename(path).split("_",1)[-1])
@app.post("/api/cloud-push")
def cloud_push():
    try: return {"ok":True,"enabled":cloud_store.enabled(),**cloud_store.push()}
    except Exception as e: return {"ok":False,"error":str(e)[:200]}
@app.get("/api/cloud-status")
def cloud_status():
    if not cloud_store.enabled(): return {"enabled":False}
    cloud_store.init()
    return {"enabled":True,
      "cloud_products":cloud_store._query("SELECT COUNT(*) c FROM cloud_products")[0]["c"],
      "cloud_images":cloud_store._query("SELECT COUNT(*) c FROM cloud_images")[0]["c"]}
@app.get("/api/export-library")
def export_library():
    import base64
    products=db.rows("SELECT * FROM products")
    images=[]
    for im in db.rows("SELECT * FROM product_images"):
        if os.path.exists(im["stored_path"]):
            images.append({"filename":im["filename"],"product_name":next((p["name"] for p in products if p["id"]==im["product_id"]),None),
                "data":base64.b64encode(open(im["stored_path"],"rb").read()).decode()})
    return {"products":[{k:p[k] for k in ("name","category","description","specs","brand","model","manufacturer","origin")} for p in products],
            "images":images}
class ImportLib(BaseModel): products:list=[]; images:list=[]
@app.post("/api/import-library")
def import_library(req:ImportLib):
    import base64
    with db.transaction():
        for p in req.products:
            specs=db.jload(p.get("specs"),[]) if isinstance(p.get("specs"),str) else (p.get("specs") or [])
            extract.upsert_product(p["name"],p.get("description",""),specs,category=p.get("category",""),
                brand=p.get("brand",""),model=p.get("model",""),manufacturer=p.get("manufacturer",""),
                origin=p.get("origin",""),source="browser-backup")
        for im in req.images:
            prod=db.row("SELECT id FROM products WHERE name=?",(im.get("product_name"),)) if im.get("product_name") else None
            try: extract.save_image_bytes(base64.b64decode(im["data"]),im.get("filename","image.png"),
                    product_id=prod["id"] if prod else None,source="browser-backup")
            except Exception: pass
    return {"ok":True,"products":len(req.products),"images":len(req.images)}
@app.get("/api/history")
def history():
    return db.rows("SELECT * FROM audit_logs ORDER BY created_at DESC LIMIT 100")

# ---------- Visual Document Workspace ----------
WS_FILES={}
@app.post("/api/workspace/upload")
async def ws_upload(files:list[UploadFile]=File(...)):
    import fitz; result=[]
    for up in files:
        path,name,size=await save_upload(up,"references")
        ext=os.path.splitext(name)[1].lower(); pdf_path=path; kind="pdf"
        try:
            if ext in (".docx",".doc",".xlsx",".pptx"):
                pdf_path=office.libreoffice_convert(path,"pdf"); kind="document"
            elif ext in (".jpg",".jpeg",".png",".webp",".bmp"):
                pdf_path=office.images_to_pdf([path],{"name":name+".pdf"})[0][0]; kind="image"
            elif ext!=".pdf":
                result.append({"file":name,"error":"Unsupported for visual workspace"}); continue
            d=fitz.open(pdf_path)
            fid=db.uid(); WS_FILES[fid]=pdf_path
            pages=[{"page":i+1,"width":round(pg.rect.width),"height":round(pg.rect.height),
                    "orientation":"landscape" if pg.rect.width>pg.rect.height else "portrait",
                    "thumb":f"/api/workspace/thumb/{fid}/{i+1}?dpi=70",
                    "preview":f"/api/workspace/thumb/{fid}/{i+1}?dpi=160"} for i,pg in enumerate(d)]
            result.append({"file_id":fid,"file":name,"kind":kind,"pages":pages,
                           "note":"Word/Office files are rendered to PDF pages for visual work; export is PDF. Original preserved." if kind=="document" else ""})
        except Exception as e:
            result.append({"file":name,"error":str(e)})
    return {"files":result}
@app.get("/api/workspace/thumb/{fid}/{page}")
def ws_thumb(fid:str,page:int,dpi:int=80):
    import fitz
    path=WS_FILES.get(fid)
    if not path or not os.path.exists(path): raise HTTPException(404,"Workspace file expired — upload again")
    d=fitz.open(path)
    if page<1 or page>len(d): raise HTTPException(404,"Page out of range")
    pix=d[page-1].get_pixmap(dpi=min(dpi,250))
    out=os.path.join(db.STORAGE,"generated",f"thumb_{fid}_{page}_{dpi}.png"); pix.save(out)
    return FileResponse(out,media_type="image/png")
class WSPage(BaseModel):
    file_id:str; page:int; rotation:int=0
class WSExport(BaseModel):
    name:str="workspace-output.pdf"; pages:list
@app.post("/api/workspace/export")
def ws_export(req:WSExport):
    import fitz; out=fitz.open()
    for p in req.pages:
        src=WS_FILES.get(p["file_id"])
        if not src: raise HTTPException(400,"A workspace file expired — re-upload and retry")
        d=fitz.open(src); idx=p["page"]-1
        out.insert_pdf(d,from_page=idx,to_page=idx)
        if p.get("rotation"):
            pg=out[-1]; pg.set_rotation((pg.rotation+p["rotation"])%360)
    fname=safe_name(req.name if req.name.endswith(".pdf") else req.name+".pdf")
    path=os.path.join(db.STORAGE,"generated",f"{db.uid()}_{fname}"); out.save(path)
    # verify
    check=fitz.open(path)
    return {"filename":fname,"pages":len(check),
            "download":f"/api/office/download?path={os.path.basename(path)}",
            "verified":len(check)==len(req.pages)}
class WSSplit(BaseModel):
    groups:list  # [{name, pages:[{file_id,page,rotation}]}]
@app.post("/api/workspace/split")
def ws_split(req:WSSplit):
    results=[]
    for g in req.groups:
        r=ws_export(WSExport(name=g.get("name","part.pdf"),pages=g["pages"]))
        results.append(r)
    return {"outputs":results}

import base64 as _b64
@app.middleware("http")
async def _auth(request, call_next):
    pw=os.environ.get("APP_PASSWORD","")
    if pw and request.url.path!="/health":
        auth=request.headers.get("authorization","")
        ok=False
        if auth.startswith("Basic "):
            try: ok=_b64.b64decode(auth[6:]).decode().split(":",1)[1]==pw
            except Exception: ok=False
        if not ok:
            return JSONResponse({"detail":"Password required"},status_code=401,
                headers={"WWW-Authenticate":'Basic realm="Catalogue Maker"'})
    return await call_next(request)
class WSEdit(BaseModel):
    name:str="edited.pdf"; file_id:str; annotations:list
@app.post("/api/workspace/edit")
def ws_edit(req:WSEdit):
    import fitz
    src=WS_FILES.get(req.file_id)
    if not src: raise HTTPException(400,"Workspace file expired — re-upload")
    d=fitz.open(src)
    def col(c):
        c=(c or "#000000").lstrip("#")
        return tuple(int(c[i:i+2],16)/255 for i in (0,2,4)) if len(c)==6 else (0,0,0)
    for a in req.annotations:
        page=d[a["page"]-1]; W,H=page.rect.width,page.rect.height
        x,y=a.get("x",0)*W,a.get("y",0)*H; w,h=a.get("w",0)*W,a.get("h",0)*H
        t=a.get("type")
        if t=="text":
            page.insert_text((x,y),a.get("text",""),fontsize=float(a.get("size",14)),color=col(a.get("color")))
        elif t=="highlight":
            page.draw_rect(fitz.Rect(x,y,x+w,y+h),color=None,fill=(1,0.9,0.2),fill_opacity=0.45,overlay=True)
        elif t=="whiteout":
            page.draw_rect(fitz.Rect(x,y,x+w,y+h),color=None,fill=(1,1,1),overlay=True)
        elif t=="rect":
            page.draw_rect(fitz.Rect(x,y,x+w,y+h),color=col(a.get("color","#ff0000")),width=2,overlay=True)
        elif t=="circle":
            page.draw_circle(fitz.Point(x+w/2,y+h/2),max(w,h)/2,color=col(a.get("color","#ff0000")),width=2)
        elif t in ("line","arrow"):
            p1,p2=fitz.Point(x,y),fitz.Point(x+w,y+h)
            page.draw_line(p1,p2,color=col(a.get("color","#ff0000")),width=2)
            if t=="arrow":
                page.draw_circle(p2,4,color=col(a.get("color","#ff0000")),fill=col(a.get("color","#ff0000")))
        elif t=="image" and a.get("image_data"):
            import base64 as _b
            data=_b.b64decode(a["image_data"].split(",")[-1])
            page.insert_image(fitz.Rect(x,y,x+(w or 150),y+(h or 100)),stream=data)
        elif t=="stamp":
            c=col(a.get("color","#c0392b")); rect=fitz.Rect(x,y,x+(w or 180),y+(h or 54))
            page.draw_rect(rect,color=c,width=2.5)
            page.insert_textbox(rect,a.get("text","APPROVED"),fontsize=15,color=c,align=1)
        elif t=="draw":
            pts=[fitz.Point(px*W,py*H) for px,py in a.get("points",[])]
            for i in range(len(pts)-1):
                page.draw_line(pts[i],pts[i+1],color=col(a.get("color","#ff0000")),width=float(a.get("size",2)))
    fname=safe_name(req.name if req.name.endswith(".pdf") else req.name+".pdf")
    path=os.path.join(db.STORAGE,"generated",f"{db.uid()}_{fname}"); d.save(path)
    return {"filename":fname,"annotations":len(req.annotations),
            "download":f"/api/office/download?path={os.path.basename(path)}"}

app.mount("/",StaticFiles(directory=os.path.join(BASE,"frontend"),html=True),name="frontend")
if __name__=="__main__":
    import uvicorn
    uvicorn.run(app,host="0.0.0.0",port=int(os.environ.get("PORT",8765)))
