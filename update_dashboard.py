#!/usr/bin/env python3
"""Verified allowlisted updater. Never reads or writes local business data."""
from __future__ import annotations
import base64, gzip, hashlib, json, os, shutil, tempfile, urllib.error, urllib.request
from pathlib import Path, PurePosixPath
from urllib.parse import quote
ROOT=Path(__file__).resolve().parent
REPOSITORY="demiliu79/wayfair-dashboard"
BRANCH="main"
MANIFEST_URL=f"https://raw.githubusercontent.com/{REPOSITORY}/{BRANCH}/update_manifest.json"
TIMEOUT=25
ALLOWLIST={"dashboard_server.py","build_combined_dashboard.py","validate_dashboard_js.mjs","requirements.txt","update_dashboard.py","README.md","启动看板.cmd"}
def safe_relative(value:str)->PurePosixPath:
    p=PurePosixPath(value)
    if not value or p.is_absolute() or any(part in ("",".","..") for part in p.parts): raise ValueError(f"Unsafe relative path: {value!r}")
    return p
def get_bytes(url:str)->bytes:
    req=urllib.request.Request(url,headers={"User-Agent":"WayfairDashboard-Updater/1.0.4","Cache-Control":"no-cache","Pragma":"no-cache"})
    with urllib.request.urlopen(req,timeout=TIMEOUT) as response: return response.read()
def target_for(relative:str)->Path:
    if relative not in ALLOWLIST: raise ValueError(f"Path is not allowlisted: {relative!r}")
    p=safe_relative(relative); target=(ROOT/Path(*p.parts)).resolve()
    if ROOT.resolve() not in target.parents: raise ValueError(f"Path escapes dashboard folder: {relative!r}")
    return target
def main()->int:
    print("[Wayfair] Checking verified program update...")
    temp=None
    try:
        manifest=json.loads(get_bytes(MANIFEST_URL).decode("utf-8"))
        if manifest.get("repository")!=REPOSITORY or manifest.get("branch")!=BRANCH: raise ValueError("Update manifest repository/branch mismatch")
        version=str(manifest["version"]); entries=manifest.get("files")
        if not isinstance(entries,list) or not entries: raise ValueError("Update manifest contains no files")
        temp=Path(tempfile.mkdtemp(prefix=".wayfair-update-",dir=ROOT)); staged=[]; changed=[]
        for entry in entries:
            relative=str(entry["path"]); target=target_for(relative); download_path=str(entry.get("download_path",relative)); safe_relative(download_path)
            expected=str(entry["sha256"]).lower()
            if len(expected)!=64 or any(c not in "0123456789abcdef" for c in expected): raise ValueError(f"Invalid SHA-256 for {relative}")
            url=f"https://raw.githubusercontent.com/{REPOSITORY}/{BRANCH}/{quote(download_path,safe='/')}"
            payload=get_bytes(url); encoding=entry.get("encoding")
            if encoding=="gzip+base64": payload=gzip.decompress(base64.b64decode(payload,validate=True))
            elif encoding not in (None,"identity"): raise ValueError(f"Unsupported payload encoding: {encoding}")
            if hashlib.sha256(payload).hexdigest()!=expected: raise ValueError(f"SHA-256 mismatch: {relative}")
            if target.exists() and hashlib.sha256(target.read_bytes()).hexdigest()==expected: continue
            staged_file=temp/"staged"/Path(*safe_relative(relative).parts); staged_file.parent.mkdir(parents=True,exist_ok=True); staged_file.write_bytes(payload)
            staged.append((staged_file,target)); changed.append(relative)
        backups=[]; replaced=[]
        try:
            for staged_file,target in staged:
                target.parent.mkdir(parents=True,exist_ok=True); backup=None
                if target.exists():
                    backup=temp/"backup"/Path(*target.relative_to(ROOT).parts); backup.parent.mkdir(parents=True,exist_ok=True); shutil.copy2(target,backup)
                backups.append((target,backup)); os.replace(staged_file,target); replaced.append(target)
        except Exception:
            for target,backup in reversed(backups):
                if target in replaced:
                    if backup and backup.exists(): os.replace(backup,target)
                    elif target.exists(): target.unlink()
            raise
        (ROOT/".dashboard_version.json").write_text(json.dumps({"version":version},ensure_ascii=False)+"\n",encoding="utf-8")
        print(f"[Wayfair] Version {version}: "+(", ".join(changed) if changed else "already up to date"))
        print("[Wayfair] Local data/store.json, backups, screenshots and uploaded source files were not touched.")
        return 0
    except (urllib.error.URLError,TimeoutError,OSError,ValueError,KeyError,json.JSONDecodeError) as exc:
        print(f"[Wayfair] Update skipped safely: {exc}")
        print("[Wayfair] Existing local program will start; local business data is unchanged.")
        return 0
    finally:
        if temp: shutil.rmtree(temp,ignore_errors=True)
if __name__=="__main__": raise SystemExit(main())
