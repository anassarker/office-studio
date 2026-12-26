import json, urllib.request, urllib.error
import db

def local_description(name, category="", specs=None, brand="", model=""):
    specs=specs or []
    parts=[f"The {name} is a {category.lower()+' ' if category else ''}product designed for professional use."]
    if brand or model:
        parts.append(f"It is offered" + (f" by {brand}" if brand else "") + (f" as model {model}" if model else "") + ".")
    if specs:
        highlights=", ".join(f"{s['key'].lower()} of {s['value']}" for s in specs[:4])
        parts.append(f"Key specifications include {highlights}.")
    else:
        parts.append("Detailed technical specifications are to be confirmed from the manufacturer datasheet before publication — none have been assumed.")
    parts.append("Please review and edit this draft description before final publication.")
    return " ".join(parts)

FREE_LLM={"provider":"free-built-in","base_url":"https://text.pollinations.ai/openai","model":"openai","api_key":"","enabled":1}
def call_ai(prompt):
    cfg=db.row("SELECT * FROM ai_config WHERE id=1")
    if not cfg or not cfg["enabled"] or not cfg["base_url"] or not cfg["model"]:
        cfg=FREE_LLM  # built-in free LLM, no key needed; user can replace/disable in Settings
    url=cfg["base_url"].rstrip("/") if cfg["base_url"].rstrip("/").endswith("/openai") else cfg["base_url"].rstrip("/")+"/chat/completions"
    body=json.dumps({"model":cfg["model"],"messages":[
        {"role":"system","content":"You write professional product catalogue copy. Never invent specifications, brands, models, certifications or origin. Mark unknown facts as 'to be confirmed'."},
        {"role":"user","content":prompt}],"temperature":0.4}).encode()
    req=urllib.request.Request(url,data=body,headers={"Content-Type":"application/json",
        **({"Authorization":f"Bearer {cfg['api_key']}"} if cfg["api_key"] else {})})
    try:
        with urllib.request.urlopen(req,timeout=60) as r:
            data=json.loads(r.read())
        return data["choices"][0]["message"]["content"].strip(), "ai:"+cfg["provider"]
    except Exception as e:
        return None, f"AI call failed ({e}) — local draft used."

def describe(name, category="", specs=None, brand="", model=""):
    prompt=(f"Write a 70-110 word catalogue description for: {name}. Category: {category or 'unknown'}. "
            f"Brand: {brand or 'unknown'}. Model: {model or 'unknown'}. "
            f"Known specifications: {json.dumps(specs or [])}. Use only these facts.")
    text,src=call_ai(prompt)
    if text: return text,src
    return local_description(name,category,specs,brand,model),src
