"""
Other File Format Tools — DOCX, and future non-Excel/PDF formats.
All functions return: {"status": "Success"|"Failure", "message": str, "output": path|None}
"""

import copy
import os
import datetime
from pathlib import Path


def _ts() -> str:
    return datetime.datetime.now().strftime("%Y%m%d_%H%M%S")


# ─────────────────────────────────────────────────────────────────────────────
# 1. Merge DOCX Files
# ─────────────────────────────────────────────────────────────────────────────

def merge_docx_files(
    folder: str,
    sort_by: str = "name",
    out_dir: str | None = None,
) -> dict:
    """
    Merge all .docx files in *folder* into one document.

    sort_by:
      "name"      — alphabetical A→Z  (default; works well with numbered filenames)
      "name_desc" — alphabetical Z→A
      "date"      — oldest modified first
      "date_desc" — newest modified first

    Note: embedded images and complex OLE objects may not transfer correctly —
    this tool is best suited for text/table documents.
    """
    try:
        from docx import Document
        from docx.oxml.ns import qn
    except ImportError as exc:
        return {"status": "Failure",
                "message": f"python-docx is required but not installed: {exc}"}

    src = Path(folder)
    if not src.is_dir():
        return {"status": "Failure", "message": f"Folder not found: {folder}"}

    # Collect .docx files, skip Word lock files (~$...)
    files = [
        f for f in src.iterdir()
        if f.is_file()
        and f.suffix.lower() == ".docx"
        and not f.name.startswith("~$")
    ]

    if not files:
        return {"status": "Failure",
                "message": "No .docx files found in the selected folder."}

    # Sort
    if sort_by == "name":
        files.sort(key=lambda f: f.name.lower())
    elif sort_by == "name_desc":
        files.sort(key=lambda f: f.name.lower(), reverse=True)
    elif sort_by == "date":
        files.sort(key=lambda f: f.stat().st_mtime)
    elif sort_by == "date_desc":
        files.sort(key=lambda f: f.stat().st_mtime, reverse=True)

    # Open the first document as the base
    try:
        base = Document(str(files[0]))
    except Exception as exc:
        return {"status": "Failure",
                "message": f"Could not open {files[0].name}: {exc}"}

    failed: list[str] = []

    for fp in files[1:]:
        try:
            src_doc = Document(str(fp))
        except Exception as exc:
            failed.append(f"{fp.name}: {exc}")
            continue

        # Add a page break at the end of the current base before appending
        base.add_page_break()

        # Copy all body children except the source document's sectPr
        # (sectPr holds section-level formatting; keeping the base's is correct)
        for elem in src_doc.element.body:
            if elem.tag == qn("w:sectPr"):
                continue
            base.element.body.append(copy.deepcopy(elem))

    dest = out_dir or folder
    os.makedirs(dest, exist_ok=True)
    out  = os.path.join(dest, f"merged_docx_{_ts()}.docx")

    try:
        base.save(out)
    except Exception as exc:
        return {"status": "Failure", "message": f"Could not save merged file: {exc}"}

    msg = f"{len(files)} file(s) merged."
    if failed:
        msg += f"  Skipped {len(failed)}: {', '.join(failed)}"

    return {
        "status":     "Success",
        "message":    msg,
        "output":     out,
        "output_dir": dest,
        "merge_order": [f.name for f in files],
    }
