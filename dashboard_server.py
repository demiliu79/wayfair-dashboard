#!/usr/bin/env python3
# Wayfair Dashboard local data service. Python 3.12+, openpyxl, tzdata.
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
from urllib.parse import urlparse, unquote
import json, csv, io, os, re, mimetypes, datetime, hashlib, math

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
OUT = ROOT / "outputs"
STORE = DATA / "store.json"
HTML = OUT / "wayfair_inventory_dashboard.html"
DATA.mkdir(exist_ok=True); OUT.mkdir(exist_ok=True)

def sanitize(value):
    if isinstance(value, dict):
        return {str(k): sanitize(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [sanitize(v) for v in value]
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.isoformat()
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)

def load_store():
    if STORE.exists():
        try: return sanitize(json.loads(STORE.read_text(encoding="utf-8")))
        except Exception: pass
    return {"version":1,"sources":{},"screenshots":[],"storage_rate":{"rows":[]}}

def save_store(obj):
    obj = sanitize(obj)
    obj["updated_at"] = datetime.datetime.now().isoformat(timespec="seconds")
    tmp=STORE.with_suffix(".tmp")
    tmp.write_text(json.dumps(obj,ensure_ascii=False,default=str,allow_nan=False),encoding="utf-8")
    tmp.replace(STORE)

def clean(v):
    if isinstance(v,(datetime.datetime,datetime.date)): return v.isoformat()
    if v is None: return None
    if isinstance(v,float) and not math.isfinite(v): return None
    if isinstance(v,str): return v.strip()
    if isinstance(v,(int,float,bool)): return v
    return str(v)

def parse_csv(raw):
    text=raw.decode("utf-8-sig",errors="replace")
    try: dialect=csv.Sniffer().sniff(text[:4096],delimiters=",\t;")
    except Exception: dialect=csv.excel
    rows=list(csv.DictReader(io.StringIO(text),dialect=dialect))
    return [{str(k).strip():clean(v) for k,v in r.items()} for r in rows]

def parse_xlsx(raw):
    if load_workbook is None: raise RuntimeError("缺少 openpyxl，请先安装 requirements.txt")
    wb=load_workbook(io.BytesIO(raw),read_only=True,data_only=True)
    sheets={}
    for ws in wb.worksheets:
        vals=ws.iter_rows(values_only=True)
        try: headers=next(vals)
        except StopIteration: continue
        headers=[str(x).strip() if x is not None else "" for x in headers]
        if not any(headers): continue
        rows=[]
        for row in vals:
            if not any(x is not None for x in row): continue
            item={}
            for i,h in enumerate(headers):
                if not h: continue
                item[h]=clean(row[i] if i<len(row) else None)
            rows.append(item)
        sheets[ws.title]=rows
    return sheets

def first_key(row, aliases):
    lookup={re.sub(r"[^a-z0-9]+","",str(k).lower()):k for k in row}
    for a in aliases:
        k=lookup.get(re.sub(r"[^a-z0-9]+","",a.lower()))
        if k is not None: return k
    return None

def date_key(row):
    k=first_key(row,["Date","Report Date","PO Date","Order Date","Settlement date","Settlement Date","PD Date","Report Week"])
    return str(row.get(k) or "")[:10] if k else ""

def identity_key(row):
    return "|".join(str(row.get(first_key(row,[a])) or "") for a in ["listing","keyword_value","keyword_match_type","campaign_name","PO Number","SPU","WEL","Product","SKU"])

def rows_for_sheets(sheets):
    return [{"_sheet":s,**r} for s,rows in sheets.items() for r in rows]

def import_file(source, filename, raw):
    store=load_store()
    ext=Path(filename).suffix.lower()
    if source in ("inventory_orders","price_change","price_competitiveness") and ext not in (".xlsx",".xlsm"):
        raise ValueError("该数据源需要 Excel 工作簿（.xlsx/.xlsm）")
    if source in ("refunds","incident_return") and ext != ".csv":
        raise ValueError("该数据源需要 CSV 文件")
    if ext in (".xlsx",".xlsm"):
        sheets=parse_xlsx(raw)
        allrows=rows_for_sheets(sheets)
    elif ext==".csv":
        sheets={"CSV":parse_csv(raw)}
        allrows=rows_for_sheets(sheets)
    else:
        raise ValueError("不支持的文件类型")

    src=store["sources"].setdefault(source,{"rows":[],"files":[]})
    if source=="inventory_orders":
        inv=src.setdefault("monthly_orders",{})
        snapshot=[]
        aging=[]
        mapping={}
        for sheet,rows in sheets.items():
            low=sheet.lower()
            if re.match(r"^(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|jun(e)?|jul(y)?|aug(ust)?|sep(tember)?|oct(ober)?|nov(ember)?|dec(ember)?|1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月)(?:[\s_\-]|订单|$)",low):
                inv[sheet]=rows
            elif "aging" in low or "库龄" in sheet.lower() or "age" in low:
                aging.extend([{"_sheet":sheet,**r} for r in rows])
            elif "inventory" in low or "库存" in sheet.lower() or "castlegate" in low:
                snapshot.extend([{"_sheet":sheet,**r} for r in rows])
            elif "mapping" in low or "对照" in sheet or "warehouse" in low or "仓库" in sheet:
                mapping[sheet]=rows
            else:
                mapping[sheet]=rows
        src["sheets"]=sheets
        src["inventory"]=snapshot
        src["aging"]=aging
        src["mappings"]=mapping
        src["files"]=[filename]
    elif source=="advertising":
        kind="Keyword" if re.search(r"kw|keyword",filename,re.I) else "Product"
        incoming=[]
        for r in allrows:
            sheet=str(r.get("_sheet",""))
            if "campaign" in sheet.lower() or "campaign" in filename.lower():
                continue
            if "keyword" in sheet.lower() or "kw" in sheet.lower(): kindrow="Keyword"
            elif "product" in sheet.lower(): kindrow="Product"
            else: kindrow=kind
            r["_report_type"]=kindrow; r["_source_file"]=filename
            incoming.append(r)
        dates={date_key(r) for r in incoming if date_key(r)}
        old=src.setdefault("rows",[])
        old=[r for r in old if not (r.get("_report_type") in set(x.get("_report_type") for x in incoming) and date_key(r) in dates)]
        src["rows"]=old+incoming
        src["files"]=list(dict.fromkeys(src.get("files",[])+[filename]))
    elif source in ("price_change","refunds","incident_return","price_competitiveness"):
        src["rows"]=allrows
        src["sheets"]=sheets
        src["files"]=[filename]
    else:
        raise ValueError("未知数据源")
    save_store(store)
    return {"source":source,"filename":filename,"rows":len(allrows),"sheets":list(sheets),"updated_at":store["updated_at"]}

class Handler(SimpleHTTPRequestHandler):
    def __init__(self,*args,**kwargs):
        super().__init__(*args,directory=str(ROOT),**kwargs)
    def send_json(self,obj,status=200):
        body=json.dumps(sanitize(obj),ensure_ascii=False,default=str,allow_nan=False).encode()
        self.send_response(status); self.send_header("Content-Type","application/json; charset=utf-8")
        self.send_header("Content-Length",str(len(body))); self.send_header("Cache-Control","no-store"); self.end_headers(); self.wfile.write(body)
    def do_GET(self):
        path=urlparse(self.path).path
        if path=="/api/data":
            return self.send_json(load_store())
        if path=="/":
            self.path="/outputs/wayfair_inventory_dashboard.html"
        return super().do_GET()
    def do_POST(self):
        path=urlparse(self.path).path
        length=int(self.headers.get("Content-Length","0"))
        raw=self.rfile.read(length)
        if path.startswith("/api/import/"):
            source=path.rsplit("/",1)[-1]
            filename=unquote(self.headers.get("X-Filename","upload.xlsx"))
            try:
                result=import_file(source,filename,raw)
                return self.send_json({"ok":True,**result})
            except Exception as e:
                return self.send_json({"ok":False,"error":str(e)},400)
        if path=="/api/screenshots":
            name=unquote(self.headers.get("X-Filename","screenshot.png"))
            ext=Path(name).suffix.lower()
            if ext not in (".png",".jpg",".jpeg",".webp"): return self.send_json({"ok":False,"error":"仅支持 PNG/JPG/WEBP"},400)
            target=DATA/"screenshots"; target.mkdir(exist_ok=True)
            safe=re.sub(r"[^A-Za-z0-9._-]+","_",Path(name).name)
            out=target/(hashlib.sha1(raw).hexdigest()[:10]+"_"+safe)
            out.write_bytes(raw)
            store=load_store(); store.setdefault("screenshots",[]).append({"name":name,"path":str(out.relative_to(ROOT)),"bytes":len(raw)})
            save_store(store)
            return self.send_json({"ok":True,"filename":name,"bytes":len(raw)})
        return self.send_json({"ok":False,"error":"unknown endpoint"},404)

def main():
    import webbrowser
    server=ThreadingHTTPServer(("127.0.0.1",8766),Handler)
    print("Wayfair Dashboard: http://127.0.0.1:8766/")
    print("Keep this window open while using the dashboard.")
    try: webbrowser.open("http://127.0.0.1:8766/")
    except Exception: pass
    server.serve_forever()

if __name__=="__main__": main()
