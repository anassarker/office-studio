import re, difflib
STOP={"the","a","an","for","with","and","of","medical","equipment","device","unit","system"}
SYN={"multipara":"multiparameter","multi":"multiparameter","parameter":"multiparameter","ecg":"electrocardiograph","bp":"blood pressure","spo2":"oxygen saturation",
"tab":"tablet","inj":"injection","cap":"capsule","syp":"syrup","oint":"ointment","sol":"solution","susp":"suspension",
"mg":"","ml":"","gm":"","g":"","mcg":"","iu":"","pcs":"","pc":"","no":"","nos":"","x":""}
def normalize(name):
    s=re.sub(r"[^a-z0-9 ]"," ",(name or "").lower())
    words=[]
    for w in s.split():
        if w.isdigit(): continue
        w=SYN.get(w,w)
        if len(w)>3 and w.endswith("s"): w=w[:-1]
        for x in w.split():
            if x not in STOP: words.append(x)
    return " ".join(words)
def tokens(name): return set(normalize(name).split())
def score(a,b):
    na,nb=normalize(a),normalize(b)
    if not na or not nb: return 0
    if na==nb: return 1.0
    ta,tb=tokens(a),tokens(b)
    jac=len(ta&tb)/max(1,len(ta|tb))
    contain=len(ta&tb)/max(1,min(len(ta),len(tb)))
    seq=difflib.SequenceMatcher(None,na,nb).ratio()
    return round(max(jac, contain*0.92, seq*0.9),3)
def level(s):
    return "exact" if s>=0.99 else "strong" if s>=0.78 else "possible" if s>=0.5 else "none"
def best_match(name, products, aliases):
    best=None; bs=0
    amap={}
    for a in aliases: amap.setdefault(a["product_id"],[]).append(a["alias"])
    for p in products:
        s=score(name,p["name"])
        for al in amap.get(p["id"],[]): s=max(s,score(name,al))
        if s>bs: bs,best=s,p
    if best and bs>=0.5: return best,bs,level(bs)
    return None,bs,"none"
