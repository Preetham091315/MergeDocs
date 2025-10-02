#!/usr/bin/env python3
"""
split_deterministic.py (zero-arg mode)

- Assumes files live in same directory as this script.
- Reads merged.docx and merge_meta.json (if present).
- If merge_meta.json not found, tries to read embedded meta inside merged.docx.
- Falls back to parsing ___DOC_START:UID:filename___ markers if needed.
- Writes outputs into ./output/ and overwrites any matching filenames there.
"""

import os
import re
import sys
import json
import shutil
from pathlib import Path
from docx import Document

BASE_DIR = os.path.dirname(__file__)
MERGED_FILENAME = "merged.docx"
META_FILENAME = "merge_meta.json"
OUTPUT_DIRNAME = "output"

MERGED_PATH = os.path.join(BASE_DIR, MERGED_FILENAME)
META_PATH = os.path.join(BASE_DIR, META_FILENAME)
OUTPUT_DIR = os.path.join(BASE_DIR, OUTPUT_DIRNAME)

# Regexes
START_RE = re.compile(r"___DOC_START:([^:]+):(.+)___")
MERGE_META_RE = re.compile(r"___MERGE_META_JSON_START___(.+?)___MERGE_META_JSON_END___", re.DOTALL)

def load_external_meta():
    if os.path.exists(META_PATH):
        try:
            with open(META_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"[warn] Failed to load external meta {META_PATH}: {e}")
    return None

def find_embedded_meta(doc: Document):
    # Look for the embedded JSON marker in paragraphs
    for p in doc.paragraphs:
        txt = p.text.strip()
        m = MERGE_META_RE.search(txt)
        if m:
            try:
                return json.loads(m.group(1))
            except Exception as e:
                print(f"[warn] Embedded meta found but JSON parse failed: {e}")
                return None
    return None

def extract_markers(doc: Document):
    paras = list(doc.paragraphs)
    markers = []
    for idx, p in enumerate(paras):
        txt = p.text.strip()
        m = START_RE.match(txt)
        if m:
            uid = m.group(1)
            name = m.group(2)
            markers.append((idx, uid, name))
    return markers, paras

def copy_paragraph_with_runs(src_paragraph, dst_document):
    new_p = dst_document.add_paragraph()
    for run in src_paragraph.runs:
        nr = new_p.add_run(run.text)
        try:
            nr.bold = run.bold
            nr.italic = run.italic
            nr.underline = run.underline
            nr.font.name = run.font.name
            nr.font.size = run.font.size
        except Exception:
            # best-effort; ignore properties we can't copy
            pass
    try:
        if src_paragraph.style is not None:
            new_p.style = src_paragraph.style
    except Exception:
        pass

def ensure_output_dir(path: str):
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p

def safe_overwrite_write(doc_obj: Document, out_path: Path):
    """
    Write document to out_path. If file exists, remove it first (attempt permission fix if needed).
    """
    try:
        if out_path.exists():
            try:
                out_path.unlink()
            except PermissionError:
                try:
                    out_path.chmod(0o666)
                    out_path.unlink()
                except Exception as e:
                    raise RuntimeError(f"Could not remove existing file {out_path}: {e}")
        # Attempt save
        doc_obj.save(str(out_path))
    except Exception as e:
        # fallback: try save to temp then move
        tmp = out_path.with_suffix(out_path.suffix + ".tmp")
        try:
            doc_obj.save(str(tmp))
            shutil.move(str(tmp), str(out_path))
        except Exception as e2:
            raise RuntimeError(f"Failed to write file {out_path}: {e} / {e2}")

def split_and_write():
    # verify merged exists
    if not os.path.exists(MERGED_PATH):
        raise SystemExit(f"Merged file not found: {MERGED_PATH}")

    print(f"[info] Reading merged file: {MERGED_PATH}")
    doc = Document(MERGED_PATH)

    # get metadata (prefer external file)
    meta = load_external_meta()
    if meta:
        print(f"[info] Loaded external metadata: {META_PATH}")
    else:
        embedded = find_embedded_meta(doc)
        if embedded:
            print("[info] Loaded embedded metadata from merged doc.")
            meta = embedded

    markers, paras = extract_markers(doc)
    if not markers:
        raise SystemExit("[error] No start markers found in merged document; cannot split reliably.")

    # Determine mapping from meta or fallback to marker order
    if meta and "files" in meta and len(meta["files"]) == len(markers):
        mapping = [(entry.get("uid"), entry.get("filename")) for entry in meta["files"]]
        print("[info] Using metadata file order for splitting.")
    else:
        mapping = [(uid, name) for (_, uid, name) in markers]
        print("[info] Using marker-derived order for splitting.")

    out_dir = ensure_output_dir(OUTPUT_DIR)
    print(f"[info] Writing split files to: {out_dir}")

    # Build positions sentinel list
    positions = [(idx, uid, name) for (idx, uid, name) in markers]
    positions.append((len(paras), None, None))

    for i in range(len(positions)-1):
        s_idx, uid, name = positions[i]
        e_idx, _, _ = positions[i+1]

        out_name = name or f"doc_part_{i+1}.docx"
        out_file = out_dir / Path(out_name).name  # ensure no directory traversal

        new_doc = Document()
        for p in paras[s_idx+1:e_idx]:
            copy_paragraph_with_runs(p, new_doc)

        # write, overwriting if exists
        try:
            safe_overwrite_write(new_doc, out_file)
            print(f"[ok] Wrote: {out_file}")
        except Exception as e:
            print(f"[error] Failed to write {out_file}: {e}")

    print("[done] Split completed.")

if __name__ == "__main__":
    try:
        split_and_write()
    except Exception as exc:
        print("Fatal error:", exc)
        sys.exit(1)
