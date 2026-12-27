"""Persistent library in Cloudflare D1, one row per product/image (survives redeploys)."""
import os, json, base64, urllib.request, threading
import db
ACCOUNT=os.environ.get("CF_ACCOUNT_ID",""); TOKEN=os.environ.get("CF_API_TOKEN",""); DBID=os.environ.get("CF_D1_ID","")
_lock=threading.Lock()
def enabled(): return bool(ACCOUNT and TOKEN and DBID)
def _query(sql,params=None):
    url=f"https://api.cloudflare.com/client/v4/accounts/{ACCOUNT}/d1/database/{DBID}/query"
    body=json.dumps({"sql":sql,"params":params or []}).encode()
    req=urllib.request.Request(url,data=body,headers={"Authorization":f"Bearer {TOKEN}","Content-Type":"application/json"})
    with urllib.request.urlopen(req,timeout=90) as r: d=json.loads(r.read())
    if not d.get("success"): raise RuntimeError(str(d.get("errors")))
    return d["result"][0]["results"]
def init():
    if not enabled(): return False
    _query("CREATE TABLE IF NOT EXISTS cloud_products(name TEXT PRIMARY KEY,data TEXT)")
    _query("CREATE TABLE IF NOT EXISTS cloud_images(id TEXT PRIMARY KEY,product_name TEXT,data TEXT)")
    return True
def push(limit=300):
    if not enabled(): return False
    with _lock:
        init()
        products=db.rows("SELECT * FROM products")
        if not products: return {'pushed_images':0}
        for p in products:
            data=json.dumps({k:p[k] for k in ("name","category","description","specs","brand","model","manufacturer","origin")})
            _query("INSERT INTO cloud_products(name,data) VALUES(?,?) ON CONFLICT(name) DO UPDATE SET data=excluded.data",[p["name"],data])
        names={p["id"]:p["name"] for p in products}
        existing={r["id"] for r in _query("SELECT id FROM cloud_images")}
        done=0
        for im in db.rows("SELECT * FROM product_images"):
            if done>=limit: break
            if im["id"] in existing: continue
            if os.path.exists(im["stored_path"]) and os.path.getsize(im["stored_path"])<1400000:
                _query("INSERT INTO cloud_images(id,product_name,data) VALUES(?,?,?) ON CONFLICT(id) DO NOTHING",
                       [im["id"],names.get(im["product_id"]),
                        base64.b64encode(open(im["stored_path"],"rb").read()).decode()]); done+=1
        return {"pushed_images":done,"cloud_images":len(existing)+done}
def pull():
    if not enabled(): return 0
    if db.row("SELECT COUNT(*) c FROM products")["c"]>0: return 0
    init()
    import extract
    count=0; offset=0
    while True:
        rows=_query("SELECT data FROM cloud_products LIMIT 200 OFFSET ?",[offset])
        if not rows: break
        with db.transaction():
            for r in rows:
                p=json.loads(r["data"])
                specs=db.jload(p.get("specs"),[]) if isinstance(p.get("specs"),str) else (p.get("specs") or [])
                extract.upsert_product(p["name"],p.get("description",""),specs,category=p.get("category",""),
                    brand=p.get("brand",""),model=p.get("model",""),manufacturer=p.get("manufacturer",""),
                    origin=p.get("origin",""),source="cloudflare-d1"); count+=1
        offset+=len(rows)
    offset=0
    while True:
        rows=_query("SELECT product_name,data FROM cloud_images LIMIT 100 OFFSET ?",[offset])
        if not rows: break
        with db.transaction():
            for r in rows:
                prod=db.row("SELECT id FROM products WHERE name=?",(r["product_name"],)) if r["product_name"] else None
                try: extract.save_image_bytes(base64.b64decode(r["data"]),"image.jpg",
                        product_id=prod["id"] if prod else None,source="cloudflare-d1")
                except Exception: pass
        offset+=len(rows)
    return count
