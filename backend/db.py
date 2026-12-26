import sqlite3, os, json, uuid, datetime, threading, time
_WRITE_LOCK=threading.Lock()
_local=threading.local()
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.environ.get("CATALOGUE_DATA", os.path.join(BASE, "data"))
STORAGE = os.path.join(DATA, "storage")
DB_PATH = os.path.join(DATA, "catalogue.db")
for d in ["references","excel","generated","images","backups"]:
    os.makedirs(os.path.join(STORAGE,d), exist_ok=True)
os.makedirs(DATA, exist_ok=True)

def now(): return datetime.datetime.now().isoformat(timespec="seconds")
def uid(): return uuid.uuid4().hex[:12]
def conn():
    c = sqlite3.connect(DB_PATH, timeout=60); c.row_factory = sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON"); c.execute("PRAGMA synchronous=NORMAL")
    c.execute("PRAGMA busy_timeout=60000"); return c

SCHEMA = """
CREATE TABLE IF NOT EXISTS reference_catalogues(id TEXT PRIMARY KEY,name TEXT,filename TEXT,stored_path TEXT,file_type TEXT,size INTEGER,style_profile TEXT,extracted_text TEXT,product_count INTEGER DEFAULT 0,created_at TEXT);
CREATE TABLE IF NOT EXISTS products(id TEXT PRIMARY KEY,name TEXT,normalized TEXT UNIQUE,category TEXT DEFAULT '',description TEXT DEFAULT '',specs TEXT DEFAULT '[]',manufacturer TEXT DEFAULT '',brand TEXT DEFAULT '',model TEXT DEFAULT '',origin TEXT DEFAULT '',verified INTEGER DEFAULT 0,source TEXT DEFAULT '',created_at TEXT,updated_at TEXT);
CREATE TABLE IF NOT EXISTS product_aliases(id TEXT PRIMARY KEY,product_id TEXT REFERENCES products(id) ON DELETE CASCADE,alias TEXT,normalized TEXT UNIQUE);
CREATE TABLE IF NOT EXISTS product_versions(id TEXT PRIMARY KEY,product_id TEXT REFERENCES products(id) ON DELETE CASCADE,version INTEGER,snapshot TEXT,note TEXT,created_at TEXT);
CREATE TABLE IF NOT EXISTS product_images(id TEXT PRIMARY KEY,product_id TEXT,filename TEXT,stored_path TEXT,source TEXT,width INTEGER,height INTEGER,hash TEXT,created_at TEXT);
CREATE TABLE IF NOT EXISTS projects(id TEXT PRIMARY KEY,name TEXT,reference_id TEXT,template TEXT DEFAULT 'classic',excel_filename TEXT,excel_path TEXT,status TEXT DEFAULT 'draft',created_at TEXT,updated_at TEXT);
CREATE TABLE IF NOT EXISTS project_items(id TEXT PRIMARY KEY,project_id TEXT REFERENCES projects(id) ON DELETE CASCADE,position INTEGER,name TEXT,quantity TEXT DEFAULT '',unit TEXT DEFAULT '',category TEXT DEFAULT '',description TEXT DEFAULT '',specs TEXT DEFAULT '[]',brand TEXT DEFAULT '',model TEXT DEFAULT '',manufacturer TEXT DEFAULT '',origin TEXT DEFAULT '',image_id TEXT,matched_product_id TEXT,match_level TEXT DEFAULT 'none',match_score REAL DEFAULT 0,needs_review INTEGER DEFAULT 1);
CREATE TABLE IF NOT EXISTS generated_documents(id TEXT PRIMARY KEY,project_id TEXT REFERENCES projects(id) ON DELETE CASCADE,filename TEXT,stored_path TEXT,qa TEXT,created_at TEXT);
CREATE TABLE IF NOT EXISTS catalogue_products(id TEXT PRIMARY KEY,project_id TEXT,product_id TEXT,UNIQUE(project_id,product_id));
CREATE TABLE IF NOT EXISTS ai_config(id INTEGER PRIMARY KEY CHECK(id=1),provider TEXT DEFAULT 'local',base_url TEXT DEFAULT '',model TEXT DEFAULT '',api_key TEXT DEFAULT '',enabled INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS audit_logs(id TEXT PRIMARY KEY,action TEXT,detail TEXT,created_at TEXT);
CREATE TABLE IF NOT EXISTS jobs(id TEXT PRIMARY KEY,file TEXT,status TEXT,result TEXT,created_at TEXT);
CREATE INDEX IF NOT EXISTS idx_products_norm ON products(normalized);
CREATE INDEX IF NOT EXISTS idx_items_project ON project_items(project_id,position);
"""
def init():
    c=conn(); c.execute("PRAGMA journal_mode=WAL"); c.executescript(SCHEMA)
    c.execute("INSERT OR IGNORE INTO ai_config(id) VALUES(1)"); c.commit(); c.close()
def rows(sql,args=()):
    if getattr(_local,"conn",None) is not None:
        return [dict(x) for x in _local.conn.execute(sql,args)]
    c=conn(); r=[dict(x) for x in c.execute(sql,args)]; c.close(); return r
def row(sql,args=()):
    r=rows(sql,args); return r[0] if r else None
def execute(sql,args=()):
    if getattr(_local,"conn",None) is not None:
        return _local.conn.execute(sql,args)
    with _WRITE_LOCK:
        for attempt in range(8):
            try:
                c=conn(); cur=c.execute(sql,args); c.commit(); c.close(); return cur
            except sqlite3.OperationalError as e:
                if "locked" not in str(e) or attempt==7: raise
                time.sleep(0.4*(attempt+1))
def audit(action,detail=""):
    execute("INSERT INTO audit_logs VALUES(?,?,?,?)",(uid(),action,detail,now()))
def jload(s,default):
    try: return json.loads(s) if s else default
    except Exception: return default

init()


from contextlib import contextmanager
@contextmanager
def transaction():
    with _WRITE_LOCK:
        c=conn(); _local.conn=c
        try:
            yield c; c.commit()
        except Exception:
            c.rollback(); raise
        finally:
            _local.conn=None; c.close()
