"""End-to-end acceptance tests. Run: .venv/bin/python tests/test_workflow.py"""
import os, sys, tempfile, io, json
os.environ["CATALOGUE_DATA"] = tempfile.mkdtemp(prefix="catmaker-test-")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "backend"))
from fastapi.testclient import TestClient
import app as appmod
c = TestClient(appmod.app)
ok = []
def check(name, cond, extra=""):
    ok.append(cond); print(("PASS" if cond else "FAIL"), name, extra)

# 1. Reference catalogue DOCX with image + specs
from docx import Document
from PIL import Image
img = io.BytesIO(); Image.new("RGB",(300,200),(30,90,160)).save(img,"PNG"); img.seek(0)
doc = Document(); doc.add_heading("Medical Equipment Catalogue",1)
doc.add_heading("Multipara Monitor",2)
doc.add_picture(img)
doc.add_paragraph("Multi-parameter patient monitor for ICU use with ECG and SpO2.")
t = doc.add_table(rows=2,cols=2); t.style='Table Grid'
t.rows[0].cells[0].text="Display"; t.rows[0].cells[1].text="12.1 inch TFT"
t.rows[1].cells[0].text="Parameters"; t.rows[1].cells[1].text="ECG, SpO2, NIBP"
doc.add_heading("Infusion Pump",2)
doc.add_paragraph("Volumetric infusion pump for controlled IV delivery.")
buf = io.BytesIO(); doc.save(buf)
r = c.post("/api/references/upload", files=[("files",("ref.docx",buf.getvalue(),
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"))])
import time as _t
_job=r.json()["jobs"][0]
for _ in range(60):
    _j=c.get(f"/api/jobs/{_job['id']}").json()
    if _j["status"] in ("done","error"): break
    _t.sleep(1)
res=_j["result"]; check("reference learned", res.get("products_detected",0)>=2, str(res.get("product_names")))
ref_id = res["id"]

# 2. Excel with alias name + new product, odd columns
from openpyxl import Workbook
wb = Workbook(); ws = wb.active
ws.append(["Qty","Item Description","Unit"]); ws.append([5,"Multi Parameter Patient Monitor","pcs"])
ws.append([2,"Infusion Pump","pcs"]); ws.append([1,"Brand New Unknown Device","pcs"]); ws.append([None,None,None])
xb = io.BytesIO(); wb.save(xb)
r = c.post("/api/excel/preview", files={"file":("items.xlsx",xb.getvalue(),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}).json()
sheet = list(r["sheets"].values())[0]
check("excel mapping detected", sheet["suggested_mapping"].get("name")==1, str(sheet["suggested_mapping"]))
p = c.post("/api/projects", json={"name":"Test Catalogue","excel_path":r["excel_path"],
    "filename":"items.xlsx","sheet":list(r["sheets"])[0],"mapping":sheet["suggested_mapping"],
    "reference_id":ref_id}).json()
check("project items", len(p["items"])==3, str([i["name"] for i in p["items"]]))
check("alias/strong match reuses description", bool(p["items"][0]["description"]) and p["items"][0]["match_level"] in ("exact","strong"),
      p["items"][0]["match_level"])
check("unknown marked review, no fabricated specs", p["items"][2]["needs_review"]==1 and p["items"][2]["specs"]==[])

# 3. Generate DOCX + QA + save to library
g = c.post(f"/api/projects/{p['id']}/generate").json()
check("docx generated QA", g["qa"]["valid_docx"] and not g["qa"]["missing_products"], str(g["qa"]))
dl = c.get(g["download"]); check("docx download", dl.status_code==200 and len(dl.content)>5000)
s = c.post(f"/api/projects/{p['id']}/save-to-library").json()
check("saved to library", s["count"]==3)
prods = c.get("/api/products").json()
check("no duplicate multipara", sum(1 for x in prods if "multipara" in x["name"].lower())==1,
      str([x["name"] for x in prods]))

# 4. Office tools sample across categories
tools = c.get("/api/office/tools").json(); check("office tools count", len(tools)>=80, str(len(tools)))
import fitz
pdf = fitz.open()
for i in range(20):
    pg = pdf.new_page(); pg.insert_text((72,72), f"PAGE {i+1} content alpha", fontsize=20)
pb = pdf.tobytes()
def run(tool, files, opts=None):
    return c.post("/api/office/run", data={"tool":tool,"options":json.dumps(opts or {})},
                  files=[("files",f) for f in files]).json()
r = run("PDF to Word",[("a.pdf",pb,"application/pdf")]); check("pdf->docx", r["ok"], str(r)[:200])
r = run("Split PDF",[("a.pdf",pb,"application/pdf")],{"ranges":"1-3;4-8"}); check("split ranges", r["ok"] and len(r["outputs"])==2)
r = run("Excel to CSV",[("i.xlsx",xb.getvalue(),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")])
check("excel->csv", r["ok"])
r = run("Formula Assistant",[],{"describe":"total price by multiplying quantity by unit price"})
check("formula assistant", r["ok"] and "B2*C2" in (r["text"] or ""))
ib = io.BytesIO(); Image.new("RGB",(200,100),(255,255,255)).save(ib,"PNG")
r = run("Images to PDF",[("x.png",ib.getvalue(),"image/png")]); check("image->pdf", r["ok"])
r = run("ZIP Files",[("a.pdf",pb,"application/pdf")]); check("zip", r["ok"])

# 5. Visual workspace: 20 pages, extract 2/5/9, reorder, rotate, delete, verify
up = c.post("/api/workspace/upload", files=[("files",("big.pdf",pb,"application/pdf"))]).json()["files"][0]
check("workspace 20 thumbnails", len(up["pages"])==20)
thumb = c.get(up["pages"][0]["thumb"]); check("thumbnail is real image", thumb.status_code==200 and len(thumb.content)>1000)
fid = up["file_id"]
exp = c.post("/api/workspace/export", json={"name":"extract.pdf","pages":[
    {"file_id":fid,"page":2},{"file_id":fid,"page":5},{"file_id":fid,"page":9,"rotation":90}]}).json()
check("extract 2,5,9 verified", exp["pages"]==3 and exp["verified"])
content = c.get(exp["download"]).content
d2 = fitz.open(stream=content, filetype="pdf")
texts = [pg.get_text() for pg in d2]
check("exported sequence correct", "PAGE 2" in texts[0] and "PAGE 5" in texts[1] and "PAGE 9" in texts[2], str(texts))
check("rotation applied", d2[2].rotation==90)
sp = c.post("/api/workspace/split", json={"groups":[
    {"name":"Part 1","pages":[{"file_id":fid,"page":i} for i in (1,2,3)]},
    {"name":"Part 2","pages":[{"file_id":fid,"page":i} for i in (4,5)]}]}).json()
check("split groups", len(sp["outputs"])==2 and sp["outputs"][0]["pages"]==3)

# 6. Persistence: dashboard after all
dash = c.get("/api/dashboard").json()
check("persistence counts", dash["projects"]>=1 and dash["products"]>=3, str(dash))
print(f"\n{sum(ok)}/{len(ok)} checks passed")
sys.exit(0 if all(ok) else 1)
