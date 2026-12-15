#!/usr/bin/env python3
# Wayfair Dashboard local data service. Python 3.12+, openpyxl, tzdata.
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
from urllib.parse import urlparse, unquote
import json, csv, io, os, re, mimetypes, datetime, hashlib, math, shutil, threading, traceback
from collections import Counter
from urllib.parse import parse_qs
VERSION='1.0.6'
STORE_LOCK=threading.RLock()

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
    try: text=raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        try: text=raw.decode("gb18030")
        except UnicodeDecodeError: raise ValueError("CSV 编码不支持，请另存为 UTF-8 CSV")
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
    wb.close()
    return sheets

def first_key(row, aliases):
    lookup={re.sub(r"[^\w]+|_","",str(k).lower()):k for k in row}
    for a in aliases:
        k=lookup.get(re.sub(r"[^\w]+|_","",a.lower()))
        if k is not None: return k
    return None

def date_key(row):
    k=first_key(row,["Date","Report Date","PO Date","Order Date","Settlement date","Settlement Date","PD Date","Report Week"])
    return str(row.get(k) or "")[:10] if k else ""

def month_key(value):
    if value is None: return ""
    if isinstance(value,(datetime.datetime,datetime.date)): return value.strftime("%Y-%m")
    text=str(value).strip()
    match=re.match(r"^(\d{4})[-/](\d{1,2})",text)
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


ORDER_DATES=["PO Date","Order Date","Order Created Date","Date","订单日期","日期"]
ORDER_IDS=["PO Number","PO #","Order Number","Order ID","Purchase Order Number","Purchase Order","订单号"]
CHANNEL_FIELDS=["Fulfillment Channel","Order Channel","Channel","渠道"]
LINE_FIELDS=["PO Line ID","PO Line Number","Order Line ID","Order Line Number","Line Item ID","Line ID","Line Number"]
def field(row, aliases):
    for alias in aliases:
        k=first_key(row,[alias])
        if k is not None and row.get(k) is not None and str(row[k]).strip(): return str(row[k]).strip()
    return ""
def channel_name(value):
    token=re.sub(r"[^a-z]","",str(value).lower())
    if "castlegate" in token or token=="cg": return "CastleGate"
    if "dropship" in token or token=="ds": return "Dropship"
    return ""
def row_channel(row):
    return channel_name(row.get("_order_channel")) or channel_name(field(row,CHANNEL_FIELDS)) or channel_name(row.get("_source_file","")) or channel_name(field(row,["Supplier","Warehouse Type","Store Name"])) or str(row.get("_order_channel") or field(row,CHANNEL_FIELDS) or field(row,["Store Name"])).strip()
def order_date(value):
    value=str(value).strip()
    for fmt in ("%Y-%m-%d","%m/%d/%Y","%Y/%m/%d","%m/%d/%y","%Y.%m.%d"):
        try: return datetime.datetime.strptime(value.split("T")[0].split(" ")[0],fmt).date().isoformat()
        except ValueError: pass
    return ""
def order_sig(row):
    obj={re.sub(r"[^\w]+|_","",str(k).lower()):str(v).strip() for k,v in row.items() if not str(k).startswith("_") and v is not None and str(v).strip()}
    return json.dumps(obj,sort_keys=True,ensure_ascii=False)
def line_key(row):
    po=field(row,ORDER_IDS); line=field(row,LINE_FIELDS)
    if line and po: return (row_channel(row).casefold(),po,"line",line)
    sku=field(row,["Item Number","Part Number","SKU"])
    if po and sku: return (row_channel(row).casefold(),po,"item",sku)
    return None
def is_order_rows(rows):
    return bool(rows and first_key(rows[0],ORDER_DATES) and first_key(rows[0],ORDER_IDS))
def normalize_order(row,filename,channel=""):
    date=order_date(field(row,ORDER_DATES))
    po=field(row,ORDER_IDS)
    if not date or not po: raise ValueError("订单行缺少有效 PO Date 或 PO Number")
    ch=channel_name(channel) or channel.strip() or channel_name(filename) or row_channel(row)
    if not ch: raise ValueError("请填写订单履约渠道 CastleGate / Dropship")
    item=dict(row)
    item["PO Date"]=date; item["PO Number"]=po; item["Fulfillment Channel"]=ch
    item["_order_channel"]=ch; item["_source_file"]=filename
    if not field(item,["Part Number"]): item["Part Number"]=field(row,["Item Number","SKU"])
    if not field(item,["Country"]): item["Country"]=field(row,["Destination Country"])
    if not field(item,["Region"]): item["Region"]=field(row,["Ship To State","Customer State"])
    if not field(item,["Store Name"]): item["Store Name"]=ch
    return item
def merge_order_rows(src, rows, filename, channel=""):
    if not rows: raise ValueError("没有订单明细")
    inv=src.setdefault("monthly_orders",{})
    grouped={}
    for row in rows:
        item=normalize_order(row,filename,channel)
        grouped.setdefault(item["PO Date"][:7],[]).append(item)
    added=updated=duplicates=0
    for month,newrows in grouped.items():
        existing=[]
        for bucket in list(inv):
            keep=[]
            for row in inv[bucket]:
                oldmonth=month_key(field(row,ORDER_DATES)) or (bucket if re.fullmatch(r"\d{4}-\d{2}",bucket) else "")
                if oldmonth==month:
                    # Normalize legacy rows only when the existing date and identifier are valid.
                    try: row=normalize_order(row,row.get("_source_file",""),row_channel(row))
                    except ValueError: pass
                    existing.append(row)
                else: keep.append(row)
            if keep: inv[bucket]=keep
            else: inv.pop(bucket,None)
        oldcounts=Counter(line_key(r) for r in existing if line_key(r))
        newcounts=Counter(line_key(r) for r in newrows if line_key(r))
        idx={line_key(r):i for i,r in enumerate(existing) if line_key(r) and oldcounts[line_key(r)]==1}
        counts=Counter((row_channel(r).casefold(),order_sig(r)) for r in existing)
        incoming_counts=Counter()
        for r in newrows:
            key=line_key(r)
            if key and newcounts[key]==1 and oldcounts[key]==1:
                i=idx[key]
                if order_sig(existing[i])==order_sig(r): duplicates+=1
                else: existing[i]=r; updated+=1
            else:
                sig=(row_channel(r).casefold(),order_sig(r)); incoming_counts[sig]+=1
                if incoming_counts[sig]<=counts[sig]: duplicates+=1
                elif key and oldcounts[key] and (oldcounts[key]>1 or newcounts[key]>1):
                    raise ValueError("同渠道同 PO / 商品存在多条不同记录且无唯一行号，请核对后再导入；本文件未保存")
                else: existing.append(r); added+=1
        inv[month]=existing
    src["files"]=list(dict.fromkeys(src.get("files",[])+[filename]))
    return {"added":added,"updated":updated,"duplicates":duplicates,"months":sorted(grouped)}

def import_file(source, filename, raw, channel=''):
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

    if source=="orders" or (source=="inventory_orders" and (ext==".csv" or (len(sheets)==1 and any(is_order_rows(rows) for rows in sheets.values())))):
        src=store["sources"].setdefault("inventory_orders",{"rows":[],"files":[]})
        orders=[r for rows in sheets.values() if is_order_rows(rows) for r in rows]
        if not orders: raise ValueError("未找到含订单日期和订单号的明细表；库存报表请选择库存入口")
        stats=merge_order_rows(src,orders,filename,channel)
        saved=save_store(store)
        return {"source":"orders","filename":filename,"rows":len(orders),"updated_at":saved["updated_at"],**stats}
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
                if re.match(r"^(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|jun(e)?|jul(y)?|aug(ust)?|sep(tember)?|oct(ober)?|nov(ember)?|dec(ember)?|1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月)(?:[\s_\-]|订单|$)",low):
                    inv[sheet]=rows
                elif "aging" in low or "库龄" in sheet.lower() or "age" in low:
                    aging.extend([{"_sheet":sheet,**r} for r in rows])
                elif "inventory" in low or "库存" in sheet.lower() or "castlegate" in low:
                    snapshot.extend([{"_sheet":sheet,**r} for r in rows])
                elif len(sheets)==1 and rows and first_key(rows[0],["SKU","Part Number","WEL","SPU","Supplier Part Number"]) and first_key(rows[0],["Available Quantity","Available Inventory","On Hand","On Hand Quantity","Inventory Quantity","Quantity Available","Available to Sell","ATS","库存数量"]):
                    snapshot.extend([{"_sheet":sheet,**r} for r in rows])
                elif "mapping" in low or "对照" in sheet or "warehouse" in low or "仓库" in sheet:
                    mapping[sheet]=rows
                else:
                    if len(sheets)==1: raise ValueError("无法识别此 Excel 的数据类型，请核对工作表名称与表头；原有数据未变更")
                    mapping[sheet]=rows
            # Partial exports must not clear unrelated snapshots.
            src.setdefault("sheets",{}).update(sheets)
            if snapshot: src["inventory"]=snapshot
            if aging: src["aging"]=aging
            if mapping: src.setdefault("mappings",{}).update(mapping)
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
        if not incoming: raise ValueError("没有可导入的 Product 或 Keyword 广告记录")
        pairs={(r.get("_report_type"),date_key(r)) for r in incoming if date_key(r)}
        old=src.setdefault("rows",[])
        old=[r for r in old if (r.get("_report_type"),date_key(r)) not in pairs]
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
        html=html.replace(old_card,old_card+chr(10)+csv_card)
    old_fetch="let r=await fetch('/api/data');if(!r.ok)throw Error('HTTP '+r.status);store=await r.json();"
    new_fetch="let r=await fetch('/api/data',{cache:'no-store'});let payload=await r.json();if(!r.ok||payload.ok===false)throw Error(payload.error||('HTTP '+r.status));store=payload;"
    html=html.replace(old_fetch,new_fetch)
    html=html.replace("本机服务响应异常：","本机数据读取失败：")

    # Update the existing page in memory; keep all existing modules and local HTML.
    html=re.sub(r'<h3>订单明细 CSV 导入</h3>.*?<div class="filemsg">.*?</div>', '<h3>多渠道订单 CSV / Excel 合并导入</h3><p>可同时选择两份以上订单明细。按订单日期归档，同月不同渠道累加；按履约渠道、PO Number、订单行号或唯一 Item Number 合并，重复记录不累加。库存、库龄及历史订单保留。</p><input type="file" data-source="orders" accept=".csv,.xlsx,.xlsm" multiple><div class="filemsg">请选择订单文件（Ctrl / Shift 多选）</div><div id="orderChannels"></div>',html,count=1,flags=re.S)
    start=html.find("async function postFile(")
    end=html.find("$('#uploadScreenshots').addEventListener",start)
    if start>=0 and end>=0:
        html=html[:start]+'''async function postFile(source,file,channel=''){
 let payload;
 try{payload=await file.arrayBuffer()}catch(e){throw Error('读取所选文件失败，请重新选择文件：'+e.message)}
 let r;
 try{r=await fetch('/api/import/'+encodeURIComponent(source)+'?filename='+encodeURIComponent(file.name)+'&channel='+encodeURIComponent(channel),{method:'POST',headers:{'Content-Type':'application/octet-stream'},body:payload,cache:'no-store'})}
 catch(e){let connected=false;try{connected=(await fetch('/api/health',{cache:'no-store'})).ok}catch(_){};throw Error(connected?'上传连接中断，服务仍在线。请确认文件已下载到本机且未被移动，重新选择文件；如仍失败请查看黑色窗口。':'本机服务连接中断，请保持启动窗口打开并重新启动看板。')}
 let j;try{j=await r.json()}catch(e){throw Error('服务返回非 JSON 响应，HTTP '+r.status+'；请检查启动窗口')}
 if(!r.ok||!j.ok)throw Error(j.error||('HTTP '+r.status));return j;
}
function orderChannelFields(){
 let input=document.querySelector('input[data-source="orders"]'), box=document.getElementById('orderChannels');if(!input||!box)return;
 box.replaceChildren();
 for(let file of input.files){let label=document.createElement('label');label.style.display='block';label.style.margin='6px 0';label.textContent=file.name+' 履约渠道（自动识别，可修改）：';let field=document.createElement('input');field.type='text';field.value=/castlegate/i.test(file.name)?'CastleGate':/dropship/i.test(file.name)?'Dropship':'';field.placeholder='如 CastleGate / Dropship';field.style.width='180px';label.append(field);box.append(label)}
}
$('#importAll').addEventListener('click',async()=>{
 let btn=$('#importAll'), status=$('#importStatus'), inputs=Array.from(document.querySelectorAll('input[data-source]')), channels=[...document.querySelectorAll('#orderChannels input')];
 let jobs=inputs.flatMap(input=>[...input.files].map((file,i)=>[input.dataset.source,file,input.dataset.source==='orders'?(channels[i]?.value||''):'']));
 if(!jobs.length){status.textContent='请先选择源文件';return}
 btn.disabled=true;let successes=[],failures=[];
 try{
 for(let [sourceName,file,channel] of jobs){status.textContent='正在导入 '+(successes.length+failures.length+1)+'/'+jobs.length+'：'+file.name;
 try{let result=await postFile(sourceName,file,channel);successes.push(file.name+'：'+result.rows+' 行'+(result.added===undefined?'':'（新增 '+result.added+'、更新 '+result.updated+'、重复 '+result.duplicates+'）'))}
 catch(e){failures.push(file.name+'：'+e.message)}}
 await loadData();
 status.textContent='成功 '+successes.length+' / '+jobs.length+'；'+successes.join('；')+(failures.length?'；失败：'+failures.join('；'):'。已保存并刷新');
 if(!failures.length){inputs.forEach(i=>{i.value='';i.nextElementSibling.textContent='已提交导入'});orderChannelFields()}
 }finally{btn.disabled=false}
});
Array.from(document.querySelectorAll('input[data-source]')).forEach(i=>i.addEventListener('change',()=>{i.nextElementSibling.textContent=[...i.files].map(f=>f.name).join('；')||'尚未选择文件';if(i.dataset.source==='orders')orderChannelFields()}));
''' + html[end:]
    html=html.replace("source.family)/i.test(k)","source.family|fulfillment.channel)/i.test(k)")
    html=html.replace("keys.filter(k=>/(","keys.sort((a,b)=>(b==='Fulfillment Channel')-(a==='Fulfillment Channel')).filter(k=>/(")
    html=html.replace("const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];","const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];")
    html=html.replace("同月不同渠道累加","同月不同履约渠道累加")
    html=html.replace("选择一个或多个文件后执行导入","V1.0.6 · 选择一个或多个文件后执行导入")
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
                with STORE_LOCK:
                    store=load_store()
                if path=="/api/health":
                    sources=store.get("sources",{})
                    inv=sources.get("inventory_orders",{})
                    ad=sources.get("advertising",{})
                    summary={k:{"rows":len(v.get("rows",[])),"files":v.get("files",[])} for k,v in sources.items() if isinstance(v,dict)}
                    summary["inventory_orders"]={"order_months":len(inv.get("monthly_orders",{})),"order_rows":sum(len(x) for x in inv.get("monthly_orders",{}).values()),"inventory_rows":len(inv.get("inventory",[])),"aging_rows":len(inv.get("aging",[])),"files":inv.get("files",[])}
                    summary["advertising"]={"rows":len(ad.get("rows",[])),"files":ad.get("files",[])}
                    return self.send_json({"ok":True,"version":VERSION,"store_path":str(STORE),"store_exists":STORE.exists(),"store_bytes":STORE.stat().st_size if STORE.exists() else 0,"updated_at":store.get("updated_at"),"sources":summary,"recovery_notice":store.get("recovery_notice")})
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
        try:
            length=int(self.headers.get("Content-Length","0"))
            if not 0<length<=200*1024*1024: raise ValueError("文件为空或超过 200 MB，请拆分后导入")
            self.connection.settimeout(180)
            raw=self.rfile.read(length)
            if len(raw)!=length: raise ValueError("上传未完成，请重新选择文件")
        except Exception as e:
            print("[Wayfair] Upload read error:",str(e),flush=True)
            return self.send_json({"ok":False,"error":str(e)},400)
        if path.startswith("/api/import/"):
            source=path.rsplit("/",1)[-1]
            params=parse_qs(urlparse(self.path).query)
            filename=params.get("filename",[unquote(self.headers.get("X-Filename","upload.xlsx"))])[0]
            channel=params.get("channel",[""])[0]
            print(f"[Wayfair] Import {source}: {filename} ({length} bytes)",flush=True)
            try:
                with STORE_LOCK:
                    result=import_file(source,filename,raw,channel)
                print(f"[Wayfair] Saved: {result['rows']} rows",flush=True)
                return self.send_json({"ok":True,**result})
            except Exception as e:
                traceback.print_exc()
                return self.send_json({"ok":False,"error":str(e) or type(e).__name__},400)
        if path=="/api/screenshots":
            name=unquote(self.headers.get("X-Filename","screenshot.png"))
            ext=Path(name).suffix.lower()
            if ext not in (".png",".jpg",".jpeg",".webp"): return self.send_json({"ok":False,"error":"仅支持 PNG/JPG/WEBP"},400)
            target=DATA/"screenshots"; target.mkdir(exist_ok=True)
            safe=re.sub(r"[^A-Za-z0-9._-]+","_",Path(name).name)
            out=target/(hashlib.sha1(raw).hexdigest()[:10]+"_"+safe)
            out.write_bytes(raw)
            with STORE_LOCK:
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
