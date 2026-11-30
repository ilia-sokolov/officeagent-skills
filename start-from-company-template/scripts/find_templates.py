"""Find company templates without being told where they are.

Usage: python find_templates.py [--search DIR ...] [--format powerpoint|word|excel|any]

Prints a JSON list of candidates, best first. Each has a "location" of organization, workgroup,
personal, attached or found, and either a local "path" or, for a library Office only knows online,
a "url" the agent cannot open by itself.

Where it looks, all read-only:
- files the user attached (common upload folders, the current folder, and any --search folder)
- Windows: Office's own settings for personal and workgroup templates, OneDrive-synced SharePoint
  libraries, and Office's cache of SharePoint listings (where the organisation's template library
  shows up once Office has displayed it)
- macOS: Office's user templates folder
"""
import argparse
import glob
import json
import os
import sys
from urllib.parse import unquote

TEMPLATE_EXT = {".potx": "powerpoint", ".potm": "powerpoint", ".dotx": "word", ".dotm": "word",
                ".xltx": "excel", ".xltm": "excel"}
DOCUMENT_EXT = {".pptx": "powerpoint", ".docx": "word", ".xlsx": "excel"}
RANK = {"organization": 0, "workgroup": 1, "attached": 2, "personal": 3, "found": 4}
UPLOAD_DIRS = ["/mnt/user-data/uploads", "/mnt/data", "/mnt/user-data"]


def candidate(path, location, source, url=None):
    name = unquote(os.path.basename(url)) if url else os.path.basename(path)
    ext = os.path.splitext(name)[1].lower()
    fmt = TEMPLATE_EXT.get(ext) or DOCUMENT_EXT.get(ext)
    item = {"name": name, "format": fmt, "location": location, "source": source,
            "isTemplateFile": ext in TEMPLATE_EXT}
    if url:
        item["url"] = url
    else:
        item["path"] = os.path.abspath(path)
    return item


def scan(folder, location, source, depth=3, include_documents=False):
    found = []
    if not folder or not os.path.isdir(folder):
        return found
    base = folder.rstrip("\\/").count(os.sep)
    for root, dirs, files in os.walk(folder):
        if root.count(os.sep) - base >= depth:
            dirs[:] = []
        # LiveContent holds Office's own downloaded building blocks, not company templates.
        dirs[:] = [d for d in dirs if not d.startswith((".", "~")) and d.lower() != "livecontent"]
        for f in files:
            if f.startswith("~$") or f.lower() in ("normal.dotm", "normalemail.dotm", "normal.dotx"):
                continue
            ext = os.path.splitext(f)[1].lower()
            if ext in TEMPLATE_EXT:
                found.append(candidate(os.path.join(root, f), location, source))
            elif include_documents and ext in DOCUMENT_EXT and "template" in f.lower():
                found.append(candidate(os.path.join(root, f), location, source))
    return found


def windows_locations():
    import winreg

    def read(root, key, value):
        try:
            with winreg.OpenKey(root, key) as k:
                return os.path.expandvars(winreg.QueryValueEx(k, value)[0])
        except OSError:
            return None

    hkcu = winreg.HKEY_CURRENT_USER
    out = []
    for app in ("PowerPoint", "Word", "Excel"):
        p = read(hkcu, rf"Software\Microsoft\Office\16.0\{app}\Options", "PersonalTemplates")
        if p:
            out.append((p, "personal", f"Office setting: {app} personal templates"))
    out.append((os.path.join(os.path.expanduser("~"), "Documents", "Custom Office Templates"),
                "personal", "Office default personal templates folder"))
    out.append((os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Templates"),
                "personal", "Office user templates folder"))
    for key in (r"Software\Policies\Microsoft\Office\16.0\Common\General",
                r"Software\Microsoft\Office\16.0\Common\General"):
        p = read(hkcu, key, "SharedTemplates")
        if p:
            out.append((p, "workgroup", "Office setting: workgroup templates"))
    # OneDrive-synced SharePoint libraries: a synced organisation template library is a local folder.
    try:
        with winreg.OpenKey(hkcu, r"Software\SyncEngines\Providers\OneDrive") as prov:
            i = 0
            while True:
                try:
                    sub = winreg.EnumKey(prov, i)
                except OSError:
                    break
                i += 1
                mount = read(hkcu, rf"Software\SyncEngines\Providers\OneDrive\{sub}", "MountPoint")
                url = read(hkcu, rf"Software\SyncEngines\Providers\OneDrive\{sub}", "UrlNamespace") or ""
                if mount and "/sites/" in url.lower():
                    out.append((mount, "found", f"OneDrive-synced SharePoint library {url}"))
    except OSError:
        pass
    return out


def office_listing_cache():
    """Office caches what its Open and New pages listed, per location, as UTF-16 JSON. A folder
    named SharePoint-<account> holds SharePoint listings, including the organisation's template
    library once Office has shown it. Undocumented: treat results as hints."""
    found = []
    base = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Office", "16.0",
                        "BackstageInAppNavCache")
    # A library's files are listed in a subfolder (one per library), the libraries themselves at
    # the top: read both levels.
    for path in glob.glob(os.path.join(base, "SharePoint-*", "**", "*.json"), recursive=True):
        try:
            raw = open(path, "rb").read()
            text = raw.decode("utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") or b"\x00" in raw[:8] else raw.decode("utf-8-sig")
            data = json.loads(text)
        except (OSError, ValueError, UnicodeDecodeError):
            continue
        container = data.get("ContainerUrl", "")
        for f in data.get("Files", []) or []:
            url = f.get("Url", "")
            if os.path.splitext(url.split("?")[0])[1].lower() in TEMPLATE_EXT:
                library = container or url.rsplit("/", 1)[0]
                found.append(candidate(None, "organization", f"Office's list of SharePoint library {library}", url=url))
    return found


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--search", action="append", default=[], help="extra folder to search")
    ap.add_argument("--format", default="any", choices=["any", "powerpoint", "word", "excel"])
    ap.add_argument("--explain", action="store_true", help="list every place searched (on stderr)")
    args = ap.parse_args()

    places = [(d, "attached", f"upload folder {d}", 2, True) for d in UPLOAD_DIRS]
    places += [(os.getcwd(), "found", "current folder", 1, True)]
    places += [(d, "attached", f"folder given with --search: {d}", 3, True) for d in args.search]
    if sys.platform == "win32":
        places += [(f, loc, src, 3, False) for f, loc, src in windows_locations()]
    elif sys.platform == "darwin":
        places.append((os.path.expanduser("~/Library/Group Containers/UBF8T346G9.Office/User Content/Templates"),
                       "personal", "Office user templates folder (macOS)", 3, False))
    results = []
    for folder, location, source, depth, docs in places:
        if args.explain:
            print(f"{'searched' if os.path.isdir(folder or '') else 'absent  '} {location:12} {folder}  ({source})", file=sys.stderr)
        results += scan(folder, location, source, depth=depth, include_documents=docs)
    if sys.platform == "win32":
        cached = office_listing_cache()
        if args.explain:
            print(f"cache    organization {len(cached)} template(s) in Office's cache of SharePoint listings", file=sys.stderr)
        results += cached

    seen, unique = set(), []
    for r in results:
        key = (r.get("path") or r.get("url") or "").lower()
        if key and key not in seen and (args.format == "any" or r["format"] == args.format):
            seen.add(key)
            unique.append(r)
    unique.sort(key=lambda r: (RANK[r["location"]], not r["isTemplateFile"], r["name"].lower()))
    json.dump(unique, sys.stdout, indent=1, ensure_ascii=False)
    print()


if __name__ == "__main__":
    main()
