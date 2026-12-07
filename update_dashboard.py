#!/usr/bin/env python3
"""Fetch verified program updates from the public Wayfair dashboard repository.

Only allowlisted application-code files are updated. Local business data under
./data, uploaded screenshots, and generated metadata are never downloaded,
read, uploaded, replaced, or deleted by this updater.
"""
from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path, PurePosixPath
import tempfile
import urllib.error
import urllib.request
from urllib.parse import quote

ROOT = Path(__file__).resolve().parent
REPOSITORY = "demiliu79/wayfair-dashboard"
BRANCH = "main"
MANIFEST_URL = f"https://raw.githubusercontent.com/{REPOSITORY}/{BRANCH}/update_manifest.json"
USER_AGENT = "WayfairDashboard-Updater/1.0"
TIMEOUT_SECONDS = 20

# Keep this list narrow. In particular, never allow data/, screenshots/, or
# generated build metadata into an update manifest.
ALLOWED_PATHS = {
    "dashboard_server.py",
    "build_combined_dashboard.py",
    "validate_dashboard_js.mjs",
    "requirements.txt",
    "update_dashboard.py",
    "README.md",
    "CHANGELOG.md",
    "订单CSV导入模板.csv",
    "outputs/wayfair_inventory_dashboard.html",
}
VERSION_FILE = ROOT / ".dashboard_version.json"


def request_bytes(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=TIMEOUT_SECONDS) as response:
        return response.read()


def safe_relative_path(value: str) -> Path:
    posix = PurePosixPath(value)
    if posix.is_absolute() or not value or any(part in ("", ".", "..") for part in posix.parts):
        raise ValueError(f"Unsafe update path: {value!r}")
    if value not in ALLOWED_PATHS:
        raise ValueError(f"Update path is not allowlisted: {value!r}")
    if posix.parts[0] in {"data", "screenshots"}:
        raise ValueError("Business-data paths are never eligible for updates")
    return ROOT.joinpath(*posix.parts)


def main() -> int:
    print("[Wayfair Dashboard] Checking program updates...")
    try:
        manifest = json.loads(request_bytes(MANIFEST_URL).decode("utf-8"))
        version = str(manifest["version"])
        files = manifest["files"]
        if not isinstance(files, list) or not files:
            raise ValueError("Update manifest contains no files")

        staged: list[tuple[Path, Path]] = []
        changed: list[str] = []
        temp_root = Path(tempfile.mkdtemp(prefix="wayfair-dashboard-update-", dir=str(ROOT)))
        try:
            for item in files:
                rel = str(item["path"])
                target = safe_relative_path(rel)
                expected = str(item["sha256"]).lower()
                if len(expected) != 64 or any(c not in "0123456789abcdef" for c in expected):
                    raise ValueError(f"Invalid SHA-256 for {rel}")
                raw_url = f"https://raw.githubusercontent.com/{REPOSITORY}/{BRANCH}/{quote(rel, safe='/')}"
                payload = request_bytes(raw_url)
                actual = hashlib.sha256(payload).hexdigest()
                if actual != expected:
                    raise ValueError(f"Checksum verification failed for {rel}")
                if target.exists() and hashlib.sha256(target.read_bytes()).hexdigest() == expected:
                    continue
                staged_path = temp_root.joinpath(*PurePosixPath(rel).parts)
                staged_path.parent.mkdir(parents=True, exist_ok=True)
                staged_path.write_bytes(payload)
                staged.append((staged_path, target))
                changed.append(rel)

            # All downloads and hashes are verified before any live file is replaced.
            for staged_path, target in staged:
                target.parent.mkdir(parents=True, exist_ok=True)
                os.replace(staged_path, target)

            (ROOT / ".dashboard_version.json").write_text(
                json.dumps({"version": version}, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
        finally:
            import shutil
            shutil.rmtree(temp_root, ignore_errors=True)

        if changed:
            print(f"[Wayfair Dashboard] Updated to {version}: " + ", ".join(changed))
        else:
            print(f"[Wayfair Dashboard] Already up to date ({version}).")
        print("[Wayfair Dashboard] Local data and screenshots were left untouched.")
        return 0
    except (urllib.error.URLError, TimeoutError, OSError, ValueError, KeyError, json.JSONDecodeError) as exc:
        # Offline or transient GitHub failure must not prevent the existing local
        # dashboard from opening.
        print(f"[Wayfair Dashboard] Update check skipped: {exc}")
        print("Starting the existing local version; local business data is unchanged.")
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
