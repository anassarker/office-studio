"""Persistent library storage in Cloudflare D1 (survives Render redeploys)."""
import os, json, base64, urllib.request, threading
import db

ACCOUNT=os.environ.get("CF_ACCOUNT_ID","")
TOKEN=os.environ.get("CF_API_TOKEN","")
DBID=os.environ.get("CF_D1_ID","")
_lock=threading.Lock()

def enabled(): return bool(ACCOUNT and TOKEN and DBID)

def _query(sql, params=None):
    url=f"https://api.cloudflare.com/client/v4/accounts/{ACCOUNT}/d1/database/{DBID}/query"
    body=json.dumps({"sql":sql,"params":params or []}).encode()
    req=urllib.request.Request(url,data=body,headers={
        "Authorization":f"Bearer {TOKEN}","Content-Type":"application/json"})
    with urllib.request.urlopen(req,timeout=60) as r:
        d=json.loads(r.read())
    if not d.get("success"): raise RuntimeError(str(d.get("errors")))
    return d["result"][0]["results"]

def init():
    if not enabled(): return False
    _query("CREATE TABLE IF NOT EXISTS library(id INTEGER PRIMARY KEY CHECK(id=1),data TEXT,updated_at TEXT)")
    return True

def push():
    """Save whole library (products+images) to D1."""
    if not enabled(): return False
    with _lock:
        products=db.rows("SELECT * FROM products")
        if not products: return False  # never overwrite cloud with empty
        images=[]
        for im in db.rows("SELECT * FROM product_images"):
            if os.path.exists(im["stored_path"]):
                images.append({"filename":im["filename"],
                    "product_name":next((p["name"] for p in products if p["id"]==im["product_id"]),None),
                    "data":base64.b64encode(open(im["stored_path"],"rb").read()).decode()})
        payload=json.dumps({"products":[{k:p[k] for k in
            ("name","category","description","specs","brand","model","manufacturer","origin")} for p in products],
            "images":images})
        _query("INSERT INTO library(id,data,updated_at) VALUES(1,?,?) "
               "ON CONFLICT(id) DO UPDATE SET data=excluded.data,updated_at=excluded.updated_at",
               [payload,db.now()])
        return True

def pull():
    """Restore library from D1 if local is empty. Returns count."""
    if not enabled(): return 0
    if db.row("SELECT COUNT(*) c FROM products")["c"]>0: return 0
    rows=_query("SELECT data FROM library WHERE id=1")
    if not rows: return 0
    data=json.loads(rows[0]["data"])
    import extract
    with db.transaction():
        for p in data.get("products",[]):
            specs=db.jload(p.get("specs"),[]) if isinstance(p.get("specs"),str) else (p.get("specs") or [])
            extract.upsert_product(p["name"],p.get("description",""),specs,
                category=p.get("category",""),brand=p.get("brand",""),model=p.get("model",""),
                manufacturer=p.get("manufacturer",""),origin=p.get("origin",""),source="cloudflare-d1")
        for im in data.get("images",[]):
            prod=db.row("SELECT id FROM products WHERE name=?",(im.get("product_name"),)) if im.get("product_name") else None
            try: extract.save_image_bytes(base64.b64decode(im["data"]),im.get("filename","image.jpg"),
                    product_id=prod["id"] if prod else None,source="cloudflare-d1")
            except Exception: pass
    return len(data.get("products",[]))
