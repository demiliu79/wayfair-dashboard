#!/usr/bin/env python3
# Wayfair Dashboard local data service. Python 3.12+, openpyxl, tzdata.
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
from urllib.parse import urlparse, unquote
import json, csv, io, os, re, mimetypes, datetime, hashlib, math, shutil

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

def empty_store():
    return {"version":1,"sources":{},"screenshots":[],"storage_rate":{"rows":[]}}

def _read_store_file(path):
    obj=json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(obj,dict) or not isinstance(obj.get("sources",{}),dict):
        raise ValueError("store.json 结构不正确")
    obj.setdefault("sources",{}); obj.setdefault("screenshots",[])
    return sanitize(obj)

def load_store():
    if not STORE.exists():
        return empty_store()
    try:
        return _read_store_file(STORE)
    except Exception as current_error:
        backup_dir=DATA/"backups"
        backups=sorted(backup_dir.glob("store-*.json"),key=lambda p:p.stat().st_mtime,reverse=True) if backup_dir.exists() else []
        for backup in backups:
            try:
                recovered=_read_store_file(backup)
                stamp=datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
                corrupt=DATA/f"store-corrupt-{stamp}.json"
                shutil.copy2(STORE,corrupt)
                shutil.copy2(backup,STORE)
                recovered["recovery_notice"]=f"检测到损坏的数据文件，已从本机备份 {backup.name} 恢复；损坏原件保留为 {corrupt.name}。"
                return recovered
            except Exception:
                continue
        raise RuntimeError(f"本机数据文件无法解析：{STORE.name}。原文件已保留，没有用空数据覆盖。原因：{current_error}")

def save_store(obj):
    obj=sanitize(obj)
    obj["updated_at"]=datetime.datetime.now().isoformat(timespec="seconds")
    DATA.mkdir(parents=True,exist_ok=True)
    if STORE.exists():
        backup_dir=DATA/"backups"; backup_dir.mkdir(exist_ok=True)
        stamp=datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        shutil.copy2(STORE,backup_dir/f"store-{stamp}.json")
        old=sorted(backup_dir.glob("store-*.json"),key=lambda p:p.stat().st_mtime,reverse=True)
        for item in old[9:]:
            try: item.unlink()
            except OSError: pass
    tmp=STORE.with_suffix(".tmp")
    tmp.write_text(json.dumps(obj,ensure_ascii=False,default=str,allow_nan=False),encoding="utf-8")
    tmp.replace(STORE)
    return obj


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
        # Wayfair exports may falsely advertise 1,048,576 used rows. Reset the
        # worksheet dimension so openpyxl reads only actual XML rows.
        try: ws.reset_dimensions()
        except Exception: pass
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

def month_key(value):
    if value is None: return ""
    if isinstance(value,(datetime.datetime,datetime.date)): return value.strftime("%Y-%m")
    text=str(value).strip()
    match=re.match(r"^(\\d{4})[-/](\\d{1,2})",text)
    if match:
        month=int(match.group(2))
        return f"{match.group(1)}-{month:02d}" if 1<=month<=12 else ""
    for fmt in ("%m/%d/%Y","%m/%d/%y","%d/%m/%Y","%Y.%m.%d"):
        try: return datetime.datetime.strptime(text[:10],fmt).strftime("%Y-%m")
        except ValueError: pass
    return ""

def identity_key(row):
    return "|".join(str(row.get(first_key(row,[a])) or "") for a in ["listing","keyword_value","keyword_match_type","campaign_name","PO Number","SPU","WEL","Product","SKU"])

def rows_for_sheets(sheets):
    return [{"_sheet":s,**r} for s,rows in sheets.items() for r in rows]

def import_file(source, filename, raw):
    store=load_store()
    ext=Path(filename).suffix.lower()
    if source in ("price_change","price_competitiveness") and ext not in (".xlsx",".xlsm"):
        raise ValueError("该数据源需要 Excel 工作簿（.xlsx/.xlsm）")
    if source=="inventory_orders" and ext not in (".xlsx",".xlsm",".csv"):
        raise ValueError("订单/库存支持 .xlsx/.xlsm；订单明细也支持 .csv")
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
        if ext==".csv":
            grouped={}
            for row in sheets.get("CSV",[]):
                key=first_key(row,["PO Date","Order Date","Date","日期","订单日期"])
                month=month_key(row.get(key) if key else None)
                if not month:
                    raise ValueError("订单 CSV 缺少有效 PO Date / Order Date，无法按月份归档")
                grouped.setdefault(month,[]).append(row)
            if not grouped: raise ValueError("订单 CSV 没有可导入的有效记录")
            for month,rows in grouped.items(): inv[month]=rows
            src.setdefault("csv_imports",[]).append({"filename":filename,"months":sorted(grouped),"rows":len(allrows)})
        else:
            snapshot=[]
            aging=[]
            mapping={}
            for sheet,rows in sheets.items():
                low=sheet.lower()
                if re.match(r"^(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|jun(e)?|jul(y)?|aug(ust)?|sep(tember)?|oct(ober)?|nov(ember)?|dec(ember)?|1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月)(?:[\\s_\\-]|订单|$)",low):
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
        src["files"]=list(dict.fromkeys(src.get("files",[])+[filename]))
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
    saved=save_store(store)
    return {"source":source,"filename":filename,"rows":len(allrows),"sheets":list(sheets),"updated_at":saved["updated_at"]}

def dashboard_html_bytes():
    html=HTML.read_text(encoding="utf-8")
    old_card='<div class="importcard"><h3>完整 库存和订单.xlsx 导入</h3><p>自动识别 1月订单–12月订单、仓库分类、All Inventory、类目运营对照表、Castlegate Inventory、dropship库龄、castlegate库龄；订单按月份替换，未上传月份保留。库存和库龄快照完整替换。</p><input type="file" data-source="inventory_orders" accept=".xlsx,.xlsm"><div class="filemsg">尚未选择文件</div></div>'
    csv_card='<div class="importcard"><h3>订单明细 CSV 导入</h3><p>按 PO Date 自动归档为 YYYY-MM；只替换 CSV 中出现的月份，未上传月份保留，不覆盖库存快照、库龄或映射。字段模板：订单CSV导入模板.csv。</p><input type="file" data-source="inventory_orders" accept=".csv" multiple><div class="filemsg">可选择一个或多个订单 CSV</div></div>'
    if "订单明细 CSV 导入" not in html:
        html=html.replace(old_card,old_card+"\\n"+csv_card)
    old_fetch="let r=await fetch('/api/data');if(!r.ok)throw Error('HTTP '+r.status);store=await r.json();"
    new_fetch="let r=await fetch('/api/data',{cache:'no-store'});let payload=await r.json();if(!r.ok||payload.ok===false)throw Error(payload.error||('HTTP '+r.status));store=payload;"
    html=html.replace(old_fetch,new_fetch)
    html=html.replace("本机服务响应异常：","本机数据读取失败：")
    return html.encode("utf-8")

class Handler(SimpleHTTPRequestHandler):
    def __init__(self,*args,**kwargs):
        super().__init__(*args,directory=str(ROOT),**kwargs)
    def send_json(self,obj,status=200):
        body=json.dumps(sanitize(obj),ensure_ascii=False,default=str,allow_nan=False).encode()
        self.send_response(status); self.send_header("Content-Type","application/json; charset=utf-8")
        self.send_header("Content-Length",str(len(body))); self.send_header("Cache-Control","no-store"); self.end_headers(); self.wfile.write(body)
    def end_headers(self):
        if self.path=="/" or self.path.lower().endswith(".html"):
            self.send_header("Cache-Control","no-store, no-cache, must-revalidate, max-age=0")
            self.send_header("Pragma","no-cache")
        super().end_headers()
    def do_GET(self):
        path=urlparse(self.path).path
        if path in ("/api/data","/api/health"):
            try:
                store=load_store()
                if path=="/api/health":
                    sources=store.get("sources",{})
                    inv=sources.get("inventory_orders",{})
                    ad=sources.get("advertising",{})
                    summary={k:{"rows":len(v.get("rows",[])),"files":v.get("files",[])} for k,v in sources.items() if isinstance(v,dict)}
                    summary["inventory_orders"]={"order_months":len(inv.get("monthly_orders",{})),"order_rows":sum(len(x) for x in inv.get("monthly_orders",{}).values()),"inventory_rows":len(inv.get("inventory",[])),"aging_rows":len(inv.get("aging",[])),"files":inv.get("files",[])}
                    summary["advertising"]={"rows":len(ad.get("rows",[])),"files":ad.get("files",[])}
                    return self.send_json({"ok":True,"store_exists":STORE.exists(),"store_bytes":STORE.stat().st_size if STORE.exists() else 0,"updated_at":store.get("updated_at"),"sources":summary,"recovery_notice":store.get("recovery_notice")})
                return self.send_json(store)
            except Exception as e:
                return self.send_json({"ok":False,"error":str(e),"store_exists":STORE.exists(),"store_path":str(STORE)},500)
        if path in ("/","/outputs/wayfair_inventory_dashboard.html"):
            if not HTML.exists(): return self.send_json({"ok":False,"error":"缺少 outputs/wayfair_inventory_dashboard.html"},503)
            body=dashboard_html_bytes()
            self.send_response(200)
            self.send_header("Content-Type","text/html; charset=utf-8")
            self.send_header("Content-Length",str(len(body)))
            self.send_header("Cache-Control","no-store, no-cache, must-revalidate, max-age=0")
            self.send_header("Pragma","no-cache")
            self.end_headers()
            self.wfile.write(body)
            return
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
