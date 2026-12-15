from pathlib import Path
import importlib.util, tempfile, zipfile, re, shutil
from io import BytesIO
ROOT=Path(__file__).resolve().parent
spec=importlib.util.spec_from_file_location("wayfair_server",ROOT/"dashboard_server.py")
mod=importlib.util.module_from_spec(spec); spec.loader.exec_module(mod)
def check(ok,msg):
    if not ok: raise AssertionError(msg)
try:
    from openpyxl import Workbook
    wb=Workbook(); ws=wb.active; ws.append(["Date","listing","spend_USD"]); ws.append(["2026-12-01","TEST",12.5])
    raw=BytesIO(); wb.save(raw); wb.close(); rebuilt=BytesIO()
    with zipfile.ZipFile(BytesIO(raw.getvalue())) as zin, zipfile.ZipFile(rebuilt,"w",zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data=zin.read(info.filename)
            if info.filename=="xl/worksheets/sheet1.xml":
                data=re.sub(rb'<dimension ref="[^"]+"',b'<dimension ref="A1:C1048576"',data,count=1)
            zout.writestr(info,data)
    check(len(mod.parse_xlsx(rebuilt.getvalue())["Sheet"])==1,"inflated XLSX range must read actual rows only")
except ImportError:
    pass
tmp=Path(tempfile.mkdtemp(prefix="wayfair-data-test-"))
try:
    mod.DATA=tmp/"data"; mod.STORE=mod.DATA/"store.json"; mod.DATA.mkdir()
    initial=mod.empty_store()
    initial["sources"]["inventory_orders"]={"monthly_orders":{"2026-10":[{"PO Number":"old"}]},"inventory":[{"SKU":"keep"}],"aging":[{"SKU":"age"}],"mappings":{"m":[{"Warehouse":"keep"}]},"files":["old.xlsx"]}
    mod.save_store(initial)
    csv=(b"PO Date,PO Number,Store Name,SPU,WEL,Part Number,Category,Warehouse,Quantity,Wholesale Price,Order Type,Region\n"
         b"2026-11-03,PO-1,Store,A,B,C,Toilets,DS,2,100,Regular,US\n"
         b"2026-12-01,PO-2,Store,D,E,F,Toilets,CG,1,150,Regular,US\n")
    result=mod.import_file("inventory_orders","orders.csv",csv)
    check(result["rows"]==2 and result["updated_at"],"CSV import response must contain timestamp")
    source=mod.load_store()["sources"]["inventory_orders"]
    check(set(source["monthly_orders"])=={"2026-10","2026-11","2026-12"},"CSV should preserve unuploaded months")
    check(source["inventory"][0]["SKU"]=="keep" and source["aging"][0]["SKU"]=="age","CSV must preserve inventory and aging")
    check(source["mappings"]["m"][0]["Warehouse"]=="keep","CSV must preserve mappings")
    csv2=b"PO Date,PO Number,Store Name,Quantity\n2026-12-01,PO-2,CastleGate,3\n2026-12-02,PO-3,CastleGate,1\n"
    csv3=b"PO Date,PO Number,Store Name,Quantity\n2026-12-01,PO-2,Dropship,2\n"
    check(mod.import_file("orders","cg.csv",csv2)["added"]==2,"first channel added")
    check(mod.import_file("orders","ds.csv",csv3)["added"]==1,"second channel added")
    check(mod.import_file("orders","cg-copy.csv",csv2)["duplicates"]==2,"repeat file must not double count")
    src=mod.load_store()["sources"]["inventory_orders"]
    check(len(src["monthly_orders"]["2026-12"])==4,"same month channels must accumulate")
    check(src["inventory"][0]["SKU"]=="keep","inventory survives multi-channel import")
    from openpyxl import Workbook
    wb=Workbook(); ws=wb.active; ws.append(["PO Date","PO Number","Quantity"]); ws.append(["2026-12-03","PO-4",1])
    buffer=BytesIO(); wb.save(buffer); wb.close()
    check(mod.import_file("orders","third.xlsx",buffer.getvalue(),"Third channel")["added"]==1,"Excel channel override")
    check(len(mod.load_store()["sources"]["inventory_orders"]["monthly_orders"]["2026-12"])==5,"third channel retained")
    # Synthetic fixtures with the exact public column names of both export families.
    # No real PO numbers, customers, addresses or source workbook data are committed.
    def make_export(headers,values,title):
        w=Workbook(); sh=w.active; sh.title=title; sh.append(headers); sh.append(values)
        buf=BytesIO(); w.save(buf); w.close(); return buf.getvalue()
    cg=make_export(["Supplier","Order ID","Store Name","PO Number","PO Date","Country","Item Number","SKU","Quantity","Wholesale Price","Sales Channel"],["Test CG","test-1","SingleChannel","TEST-CG-1","01/05/2026","US","TEST-A","TEST-SKU",2,10,"Other"],"CastleGate_SC_Export")
    ds=make_export(["Warehouse Name","Store Name","PO Number","PO Date","Item Number","SKU","Quantity","Wholesale Price","Destination Country","Sales Channel"],["Test warehouse","Wayfair","TEST-DS-1","01/06/2026","TEST-A","TEST-SKU",1,20,"US","Other"],"Dropship_PO_Export")
    check(mod.import_file("orders","CastleGate_SC_Export.xlsx",cg)["added"]==1,"CastleGate workbook accepted")
    check(mod.import_file("orders","Dropship_PO_Export.xlsx",ds)["added"]==1,"Dropship workbook accepted")
    check(mod.import_file("orders","CastleGate_SC_Export.xlsx",cg)["duplicates"]==1,"repeat CastleGate dedup")
    check(mod.import_file("orders","Dropship_PO_Export.xlsx",ds)["duplicates"]==1,"repeat Dropship dedup")
    jan=mod.load_store()["sources"]["inventory_orders"]["monthly_orders"]["2026-01"]
    check(len(jan)==2 and {r["Fulfillment Channel"] for r in jan}=={"CastleGate","Dropship"},"fulfillment channels remain separate")
    check({r["PO Date"] for r in jan}=={"2026-01-05","2026-01-06"},"US date normalization")
    check(all(r["Part Number"]=="TEST-A" and r["Country"]=="US" for r in jan),"item and country mapping")
    check(sum(r["Quantity"]*r["Wholesale Price"] for r in jan)==40,"sales totals")
    fixture=tmp/"test-ui.html"
    fixture.write_text("""<html><div class="importcard"><h3>订单明细 CSV 导入</h3><p>Old</p><input data-source="inventory_orders"><div class="filemsg">Old</div></div><script>async function postFile(source,file){} 
$('#uploadScreenshots').addEventListener('click',()=>{});</script></html>""",encoding="utf-8")
    mod.HTML=fixture
    served=mod.dashboard_html_bytes().decode()
    check('data-source="orders"' in served and 'multiple' in served,"multi-file order input")
    check("inputs=Array.from(document.querySelectorAll('input[data-source]'))" in served,"all file inputs collected as array")
    check("Array.from(document.querySelectorAll('input[data-source]')).forEach" in served,"file input listeners use collection")
    check("file.arrayBuffer()" in served,"read file before POST")
    js=re.search(r"<script>([\s\S]*?)</script>",served).group(1)
    jsfile=tmp/"test-ui.js"; jsfile.write_text(js,encoding="utf-8")
    import subprocess
    subprocess.run(["node","--check",str(jsfile)],check=True)
    mod.STORE.write_text("{broken",encoding="utf-8")
    recovered=mod.load_store()
    check("recovery_notice" in recovered and list(mod.DATA.glob("store-corrupt-*.json")),"corrupt store must be preserved and backup restored")
finally:
    shutil.rmtree(tmp,ignore_errors=True)
print("Wayfair data-access regression tests: PASS")
