#!/usr/bin/env python3
from pathlib import Path
import json, datetime, re, sys
ROOT=Path(__file__).resolve().parent
STORE=ROOT/"data"/"store.json"
HTML=ROOT/"outputs"/"wayfair_inventory_dashboard.html"
if not STORE.exists(): raise SystemExit("缺少 data/store.json")
if not HTML.exists(): raise SystemExit("缺少统一看板 HTML")
data=json.loads(STORE.read_text(encoding="utf-8"))
data.setdefault("sources",{}).setdefault("orders_csv",{"rows":[],"monthly_orders":{},"files":[],"months_updated":[]})
required=["inventory_orders","orders_csv","advertising","price_change","refunds","incident_return","price_competitiveness"]
missing=[x for x in required if x not in data.get("sources",{})]
if missing: raise SystemExit("数据源结构缺失："+", ".join(missing))
html=HTML.read_text(encoding="utf-8")
required_views=["overview","inventory","aging","sales","monthly","advertising","price","orders","refunds","imports","audit"]
missing_views=[v for v in required_views if f'data-view="{v}"' not in html]
if missing_views: raise SystemExit("看板模块缺失："+", ".join(missing_views))
meta={"version":"1.0.2","built_at":datetime.datetime.now().isoformat(timespec="seconds"),
      "advertising_rows":len(data["sources"]["advertising"].get("rows",[])),
      "inventory_order_months":len(data["sources"]["inventory_orders"].get("monthly_orders",{})),
      "orders_csv_months":len(data["sources"]["orders_csv"].get("monthly_orders",{})),
      "sources":{k:len(v.get("rows",[])) for k,v in data["sources"].items()}}
(ROOT/"outputs"/"build_metadata.json").write_text(json.dumps(meta,ensure_ascii=False,indent=2),encoding="utf-8")
print("Build validation passed:",meta)
