#!/usr/bin/env python3
from pathlib import Path
import json, datetime
ROOT=Path(__file__).resolve().parent
STORE=ROOT/"data"/"store.json"
HTML=ROOT/"outputs"/"wayfair_inventory_dashboard.html"
if not HTML.exists(): raise SystemExit("缺少统一看板 HTML")
if not STORE.exists():
    print("本机数据尚未导入；保留空数据状态，不生成虚假业务指标。")
    raise SystemExit(0)
data=json.loads(STORE.read_text(encoding="utf-8"))
sources=data.get("sources",{}); inv=sources.get("inventory_orders",{}); ad=sources.get("advertising",{})
meta={"version":"1.0.6","built_at":datetime.datetime.now().isoformat(timespec="seconds"),
      "advertising_rows":len(ad.get("rows",[])),
      "inventory_order_months":len(inv.get("monthly_orders",{})),
      "inventory_rows":len(inv.get("inventory",[])),
      "sources":{k:len(v.get("rows",[])) if isinstance(v,dict) else 0 for k,v in sources.items()}}
(ROOT/"outputs"/"build_metadata.json").write_text(json.dumps(meta,ensure_ascii=False,indent=2),encoding="utf-8")
print("Local dashboard data summary:",meta)
