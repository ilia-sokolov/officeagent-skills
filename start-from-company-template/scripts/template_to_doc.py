"""Make a new document from a template, leaving the template untouched.

Usage: python template_to_doc.py <template> <output>

.potx -> .pptx, .dotx -> .docx, .xltx -> .xlsx. A .pptx/.docx/.xlsx used as a template is copied
as it is. The template is only read; the output must be a different file. Macro-enabled templates
(.potm, .dotm, .xltm) are refused: save them as an ordinary template first.
"""
import os
import shutil
import sys
import zipfile

MAIN_TYPES = {
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml":
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml":
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml":
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
}
OUTPUT_EXT = {".potx": ".pptx", ".dotx": ".docx", ".xltx": ".xlsx",
              ".pptx": ".pptx", ".docx": ".docx", ".xlsx": ".xlsx"}


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    src, out = sys.argv[1], sys.argv[2]
    ext = os.path.splitext(src)[1].lower()
    if ext in (".potm", ".dotm", ".xltm"):
        sys.exit("This is a macro-enabled template. Ask the user for the ordinary .potx/.dotx/.xltx "
                 "version, or to save it as one; macros are not carried into new documents here.")
    if ext not in OUTPUT_EXT:
        sys.exit(f"Not an Office template or document: {src}")
    want = OUTPUT_EXT[ext]
    if os.path.splitext(out)[1].lower() != want:
        sys.exit(f"The output for a {ext} file must end in {want}")
    if os.path.abspath(src) == os.path.abspath(out):
        sys.exit("The output must be a new file; the template is never overwritten.")
    if ext in (".pptx", ".docx", ".xlsx"):
        shutil.copyfile(src, out)
        print(f"Copied {src} to {out}")
        return

    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                for old, new in MAIN_TYPES.items():
                    text = text.replace(old, new)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    print(f"Created {out} from the template {src}")


if __name__ == "__main__":
    main()
