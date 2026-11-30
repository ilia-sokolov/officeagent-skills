"""Zip a skill folder for upload to Claude (Settings > Skills).

Usage: python tools/package_skill.py [skill-folder] [output-dir]

Defaults: start-from-company-template -> dist/start-from-company-template.zip. The zip holds the
skill folder itself, so SKILL.md is at <skill>/SKILL.md inside it. Caches and editor files are left out.
"""
import os
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKIP_DIRS = {"__pycache__", ".pytest_cache", ".git"}
SKIP_FILES = {".DS_Store", "Thumbs.db"}


def main():
    skill = sys.argv[1] if len(sys.argv) > 1 else "start-from-company-template"
    out_dir = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "dist")
    src = os.path.join(ROOT, skill)
    if not os.path.isfile(os.path.join(src, "SKILL.md")):
        sys.exit(f"{src} has no SKILL.md")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, os.path.basename(skill) + ".zip")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for root, dirs, files in os.walk(src):
            dirs[:] = sorted(d for d in dirs if d not in SKIP_DIRS)
            for f in sorted(files):
                if f in SKIP_FILES or f.endswith(".pyc"):
                    continue
                path = os.path.join(root, f)
                z.write(path, os.path.relpath(path, os.path.dirname(src)).replace(os.sep, "/"))
    print(f"Wrote {out} ({os.path.getsize(out)} bytes)")


if __name__ == "__main__":
    main()
