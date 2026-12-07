#!/usr/bin/env python3
"""Verified, allowlisted updater for the local Wayfair dashboard."""
from __future__ import annotations
import hashlib, json, os, shutil, tempfile, urllib.error, urllib.request
from pathlib import Path, PurePosixPath
from urllib.parse import quote
ROOT = Path(__file__).resolve().parent
REPOSITORY = "demiliu79/wayfair-dashboard"
BRANCH = "main"
MANIFEST_URL = f"https://raw.githubusercontent.com/{REPOSITORY}/{BRANCH}/update_manifest.json"
TIMEOUT = 20
ALLOWLIST = {"dashboard_server.py","build_combined_dashboard.py","validate_dashboard_js.mjs","requirements.txt","update_dashboard.py","README.md","启动看板.cmd","outputs/wayfair_inventory_dashboard.html"}
def get_bytes(url: str) -> bytes:
    request = urllib.request.Request(url, headers={"User-Agent":"WayfairDashboard-Updater/1.0","Cache-Control":"no-cache"})
    with urllib.request.urlopen(request, timeout=TIMEOUT) as response: return response.read()
def target_for(relative: str) -> Path:
    item=PurePosixPath(relative)
    if item.is_absolute() or not relative or any(part in ("",".","..") for part in item.parts): raise ValueError(f"Unsafe path: {relative!r}")
    if relative not in ALLOWLIST: raise ValueError(f"Path is not allowlisted: {relative!r}")
    if item.parts[0] in {"data","screenshots"}: raise ValueError("Local business data is never updateable")
    return ROOT.joinpath(*item.parts)
def main() -> int:
    print("[Wayfair] Checking for program updates...")
    temp=None
    try:
        manifest=json.loads(get_bytes(MANIFEST_URL).decode("utf-8"))
        version=str(manifest["version"]); files=manifest["files"]
        if not isinstance(files,list) or not files: raise ValueError("Empty update manifest")
        temp=Path(tempfile.mkdtemp(prefix=".wayfair-update-",dir=ROOT))
        staged=[]; changed=[]
        for entry in files:
            relative=str(entry["path"]); target=target_for(relative)
            download_path=str(entry.get("download_path",relative)); item=PurePosixPath(download_path)
            if item.is_absolute() or any(part in ("",".","..") for part in item.parts): raise ValueError(f"Unsafe download path: {download_path!r}")
            expected=str(entry["sha256"]).lower()
            if len(expected)!=64 or any(c not in "0123456789abcdef" for c in expected): raise ValueError(f"Invalid SHA-256: {relative}")
            url=f"https://raw.githubusercontent.com/{REPOSITORY}/{BRANCH}/{quote(download_path,safe='/')}"
            payload=get_bytes(url)
            if entry.get("encoding")=="lzma+base64":
                import base64,lzma
                payload=lzma.decompress(base64.b64decode(payload))
            elif entry.get("encoding")=="gzip+base64":
                import base64,gzip
                payload=gzip.decompress(base64.b64decode(payload))
            if hashlib.sha256(payload).hexdigest()!=expected: raise ValueError(f"SHA-256 mismatch: {relative}")
            if target.exists() and hashlib.sha256(target.read_bytes()).hexdigest()==expected: continue
            staged_file=temp.joinpath(*PurePosixPath(relative).parts); staged_file.parent.mkdir(parents=True,exist_ok=True); staged_file.write_bytes(payload)
            staged.append((staged_file,target)); changed.append(relative)
        for staged_file,target in staged:
            target.parent.mkdir(parents=True,exist_ok=True); os.replace(staged_file,target)
        (ROOT/".dashboard_version.json").write_text(json.dumps({"version":version},ensure_ascii=False)+"\n",encoding="utf-8")
        print(f"[Wayfair] Updated to {version}: "+(", ".join(changed) if changed else "already current"))
        print("[Wayfair] Local data/store.json and data/screenshots were not touched.")
        return 0
    except (urllib.error.URLError,TimeoutError,OSError,ValueError,KeyError,json.JSONDecodeError) as exc:
        print(f"[Wayfair] Update check skipped: {exc}")
        print("[Wayfair] Starting the existing local version; local data is unchanged.")
        return 0
    finally:
        if temp: shutil.rmtree(temp,ignore_errors=True)
if __name__=="__main__": raise SystemExit(main())
