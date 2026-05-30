"""
File Explorer Tools — pure stdlib + pandas, no extra dependencies.
All functions return: {"status": "Success"|"Failure", "message": str, "output": path|None}
"""

import os
import shutil
import hashlib
import datetime
from collections import defaultdict
from pathlib import Path

import pandas as pd

DEFAULT_CATEGORIES: dict[str, list[str]] = {
    "Excel":       [".xlsx", ".xls", ".xlsm", ".xlsb", ".csv"],
    "PDF":         [".pdf"],
    "Word":        [".docx", ".doc", ".odt"],
    "PowerPoint":  [".pptx", ".ppt"],
    "Images":      [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff", ".webp", ".svg"],
    "Archives":    [".zip", ".rar", ".7z", ".tar", ".gz", ".bz2"],
    "Text":        [".txt", ".log", ".md", ".rst"],
    "JSON_XML":    [".json", ".xml", ".yaml", ".yml"],
    "Database":    [".db", ".sqlite", ".sql", ".mdb", ".accdb"],
    "Code":        [".py", ".js", ".ts", ".html", ".css", ".java", ".cpp", ".c"],
    "Audio":       [".mp3", ".wav", ".aac", ".flac", ".ogg"],
    "Video":       [".mp4", ".avi", ".mkv", ".mov", ".wmv"],
    "Executables": [".exe", ".msi", ".bat", ".sh"],
    "Shortcuts":   [".lnk", ".url"],
}


def _ts() -> str:
    return datetime.datetime.now().strftime("%Y%m%d_%H%M%S")


def _out_path(folder: str, stem: str, ext: str = ".xlsx") -> str:
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, f"{stem}_{_ts()}{ext}")


# ─────────────────────────────────────────────────────────────────────────────
# 1. Folder Walker
# ─────────────────────────────────────────────────────────────────────────────

def walk_folder(
    root_path: str,
    extensions: list[str] | None = None,
    max_depth: int | None = None,
    out_dir: str | None = None,
) -> dict:
    root = Path(root_path)
    if not root.is_dir():
        return {"status": "Failure", "message": f"Folder not found: {root_path}"}

    # Normalise extension filter to lowercase with leading dot
    if extensions:
        exts = {
            e.lower() if e.startswith(".") else f".{e.lower()}"
            for e in extensions if e.strip()
        }
    else:
        exts = None

    rows: list[dict] = []
    for dirpath, dirnames, filenames in os.walk(root, followlinks=False):
        depth = len(Path(dirpath).relative_to(root).parts)
        if max_depth is not None and depth > max_depth:
            dirnames.clear()
            continue
        for fn in sorted(filenames):
            ext = Path(fn).suffix.lower()
            if exts and ext not in exts:
                continue
            fp = Path(dirpath) / fn
            try:
                stat = fp.stat()
                size_kb = round(stat.st_size / 1024, 2)
                modified = datetime.datetime.fromtimestamp(stat.st_mtime).strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
            except OSError:
                size_kb = 0.0
                modified = "N/A"
            rows.append({
                "File Name":     fn,
                "Folder":        str(Path(dirpath).relative_to(root)),
                "Full Path":     str(fp),
                "Extension":     ext,
                "Size (KB)":     size_kb,
                "Date Modified": modified,
            })

    if not rows:
        return {"status": "Failure", "message": "No files found matching the criteria."}

    dest = out_dir or str(root)
    out  = _out_path(dest, "folder_walk")
    pd.DataFrame(rows).to_excel(out, index=False)
    return {
        "status":  "Success",
        "message": f"{len(rows)} file(s) found and written to report.",
        "output":  out,
        "output_dir": dest,
    }


# ─────────────────────────────────────────────────────────────────────────────
# 2. Bulk Create Folders
# ─────────────────────────────────────────────────────────────────────────────

def create_folders_bulk(root_path: str, names_text: str) -> dict:
    root = Path(root_path)
    if not root.is_dir():
        return {"status": "Failure", "message": f"Root folder not found: {root_path}"}

    lines = [ln.strip() for ln in names_text.splitlines() if ln.strip()]
    if not lines:
        return {"status": "Failure", "message": "No folder names provided."}

    created: list[str] = []
    existed: list[str] = []
    failed:  list[str] = []

    for name in lines:
        target = root / name
        try:
            if target.exists():
                existed.append(str(target))
            else:
                target.mkdir(parents=True, exist_ok=False)
                created.append(str(target))
        except Exception as exc:
            failed.append(f"{name} — {exc}")

    status = "Failure" if (not created and not existed) else "Success"

    parts: list[str] = []
    if created: parts.append(f"Created: {len(created)}")
    if existed: parts.append(f"Already existed: {len(existed)}")
    if failed:  parts.append(f"Failed: {len(failed)}")

    details = "\n".join(
        [f"+ {c}" for c in created]
        + [f"= {e}  (already exists)" for e in existed]
        + [f"! {f}" for f in failed]
    )

    return {
        "status":  status,
        "message": " | ".join(parts) if parts else "Nothing to do.",
        "details": details,
        "output_dir": str(root),
    }


# ─────────────────────────────────────────────────────────────────────────────
# 3. Bulk Rename Files
# ─────────────────────────────────────────────────────────────────────────────

def rename_files_bulk(
    folder: str,
    prefix: str = "",
    suffix: str = "",
    find_text: str = "",
    replace_text: str = "",
    add_mod_date: bool = False,
    start_number: int = 0,
    out_dir: str | None = None,
) -> dict:
    src = Path(folder)
    if not src.is_dir():
        return {"status": "Failure", "message": f"Folder not found: {folder}"}

    files = sorted([f for f in src.iterdir() if f.is_file()])
    if not files:
        return {"status": "Failure", "message": "No files found in the folder."}

    rows: list[dict] = []
    seq = start_number

    for f in files:
        stem = f.stem
        ext  = f.suffix

        # 1. Find / replace inside the stem
        if find_text:
            stem = stem.replace(find_text, replace_text)

        # 2. Prepend modification date
        if add_mod_date:
            try:
                mtime = datetime.datetime.fromtimestamp(f.stat().st_mtime)
                stem  = mtime.strftime("%Y%m%d") + "_" + stem
            except OSError:
                pass

        # 3. Apply prefix / suffix
        new_stem = f"{prefix}{stem}{suffix}"

        # 4. Sequential number as outermost prefix
        if start_number > 0:
            new_stem = f"{seq:04d}_{new_stem}"
            seq += 1

        new_name = new_stem + ext
        new_path = src / new_name

        # Unchanged
        if new_path == f:
            rows.append({"Old Name": f.name, "New Name": new_name, "Status": "Unchanged"})
            continue

        # Resolve collision
        counter = 1
        while new_path.exists():
            new_path = src / f"{new_stem}_{counter}{ext}"
            counter += 1
        new_name = new_path.name

        try:
            f.rename(new_path)
            rows.append({"Old Name": f.name, "New Name": new_name, "Status": "Renamed"})
        except Exception as exc:
            rows.append({"Old Name": f.name, "New Name": new_name, "Status": f"Error: {exc}"})

    dest = out_dir or folder
    out  = _out_path(dest, "rename_report")
    pd.DataFrame(rows).to_excel(out, index=False)

    renamed = sum(1 for r in rows if r["Status"] == "Renamed")
    return {
        "status":  "Success",
        "message": f"{renamed}/{len(rows)} file(s) renamed. Report saved.",
        "output":  out,
        "output_dir": dest,
    }


# ─────────────────────────────────────────────────────────────────────────────
# 4. Auto Sort Files
# ─────────────────────────────────────────────────────────────────────────────

def auto_sort_files(
    source_folder: str,
    dest_folder: str,
    categories: dict[str, list[str]] | None = None,
    action: str = "move",
    out_dir: str | None = None,
) -> dict:
    src = Path(source_folder)
    dst = Path(dest_folder)

    if not src.is_dir():
        return {"status": "Failure", "message": f"Source folder not found: {source_folder}"}

    cats = categories if categories else DEFAULT_CATEGORIES

    # Build extension → category lookup (lowercase)
    ext_map: dict[str, str] = {}
    for cat, exts in cats.items():
        for ext in exts:
            key = ext.lower() if ext.startswith(".") else f".{ext.lower()}"
            ext_map[key] = cat

    files = [f for f in src.iterdir() if f.is_file()]
    if not files:
        return {"status": "Failure", "message": "No files found in source folder."}

    rows: list[dict] = []
    for f in sorted(files):
        ext      = f.suffix.lower()
        category = ext_map.get(ext, "_Uncategorized")
        cat_dir  = dst / category
        cat_dir.mkdir(parents=True, exist_ok=True)
        target   = cat_dir / f.name

        # Resolve collision
        counter = 1
        while target.exists():
            target = cat_dir / f"{f.stem}_{counter}{f.suffix}"
            counter += 1

        status = "OK"
        try:
            if action == "move":
                shutil.move(str(f), str(target))
            else:
                shutil.copy2(str(f), str(target))
        except Exception as exc:
            status = f"Error: {exc}"
            target = f  # keep original path in report on failure

        rows.append({
            "File Name": f.name,
            "Category":  category,
            "Action":    action.capitalize(),
            "From":      str(f),
            "To":        str(target),
            "Status":    status,
        })

    report_dir = out_dir or dest_folder
    os.makedirs(report_dir, exist_ok=True)
    out = _out_path(report_dir, "sort_report")
    pd.DataFrame(rows).to_excel(out, index=False)

    ok = sum(1 for r in rows if r["Status"] == "OK")
    return {
        "status":  "Success",
        "message": f"{ok}/{len(rows)} file(s) {action}d. Report saved.",
        "output":  out,
        "output_dir": report_dir,
    }


# ─────────────────────────────────────────────────────────────────────────────
# 5. Duplicate File Finder
# ─────────────────────────────────────────────────────────────────────────────

def _md5(path: Path) -> str:
    h = hashlib.md5()
    try:
        with open(path, "rb") as fh:
            for chunk in iter(lambda: fh.read(65536), b""):
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return ""


def find_duplicates(root_folder: str, out_dir: str | None = None) -> dict:
    root = Path(root_folder)
    if not root.is_dir():
        return {"status": "Failure", "message": f"Folder not found: {root_folder}"}

    all_files: list[Path] = []
    for dirpath, _, filenames in os.walk(root, followlinks=False):
        for fn in filenames:
            all_files.append(Path(dirpath) / fn)

    if not all_files:
        return {"status": "Failure", "message": "No files found in the folder."}

    # Build hash map and name map in a single pass
    hash_map: dict[str, list[Path]] = defaultdict(list)
    name_map: dict[str, list[Path]] = defaultdict(list)

    for fp in all_files:
        h = _md5(fp)
        if h:
            hash_map[h].append(fp)
        name_map[fp.name].append(fp)

    # Sheet 1 — exact duplicates (same hash, >1 file)
    exact_rows: list[dict] = []
    group = 1
    for h, paths in sorted(hash_map.items()):
        if len(paths) > 1:
            for p in paths:
                try:
                    size_kb = round(p.stat().st_size / 1024, 2)
                except OSError:
                    size_kb = 0.0
                exact_rows.append({
                    "Group #":   group,
                    "File Name": p.name,
                    "Full Path": str(p),
                    "Size (KB)": size_kb,
                    "MD5 Hash":  h,
                })
            group += 1

    # Sheet 2 — name clashes (same filename, different content)
    name_rows: list[dict] = []
    for name, paths in sorted(name_map.items()):
        if len(paths) > 1:
            hashes = [_md5(p) for p in paths]
            if len(set(h for h in hashes if h)) > 1:  # at least two different hashes
                for p, h in zip(paths, hashes):
                    try:
                        size_kb = round(p.stat().st_size / 1024, 2)
                    except OSError:
                        size_kb = 0.0
                    name_rows.append({
                        "File Name": name,
                        "Full Path": str(p),
                        "MD5 Hash":  h,
                        "Size (KB)": size_kb,
                    })

    if not exact_rows and not name_rows:
        return {
            "status":  "Success",
            "message": f"No duplicates found in {len(all_files)} file(s).",
            "output":  None,
        }

    dest = out_dir or root_folder
    os.makedirs(dest, exist_ok=True)
    out  = _out_path(dest, "duplicate_report")

    empty_exact = pd.DataFrame(columns=["Group #", "File Name", "Full Path", "Size (KB)", "MD5 Hash"])
    empty_name  = pd.DataFrame(columns=["File Name", "Full Path", "MD5 Hash", "Size (KB)"])

    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        (pd.DataFrame(exact_rows) if exact_rows else empty_exact).to_excel(
            writer, sheet_name="Exact Duplicates (Same Hash)", index=False)
        (pd.DataFrame(name_rows) if name_rows else empty_name).to_excel(
            writer, sheet_name="Name Clash (Diff Content)", index=False)

    parts: list[str] = []
    if exact_rows:
        parts.append(f"{group - 1} group(s) of exact duplicates")
    if name_rows:
        clashing_names = len({r["File Name"] for r in name_rows})
        parts.append(f"{clashing_names} name clash(es)")

    return {
        "status":  "Success",
        "message": " | ".join(parts) + f" found in {len(all_files)} file(s).",
        "output":  out,
        "output_dir": dest,
    }
