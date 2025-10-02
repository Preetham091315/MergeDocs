#!/usr/bin/env python3
"""
merge_deterministic.py
Merges .docx files in the order specified by order.json (robust filename resolution).
Embeds deterministic markers (DOC01, DOC02, ...) and writes merge_meta.json.
Produces merged.docx and merge_meta.json in the script folder.
"""

import os
import re
import json
import sys
from docx import Document
from docxcompose.composer import Composer
from docx.enum.section import WD_SECTION

BASE_DIR = os.path.dirname(__file__)
SOURCE_DIR = os.path.join(BASE_DIR, "Source Documents")
ORDER_JSON = os.path.join(BASE_DIR, "order.json")

MERGED_OUT = os.path.join(BASE_DIR, "merged.docx")
META_OUT = os.path.join(BASE_DIR, "merge_meta.json")

START_MARKER_TPL = "___DOC_START:{uid}:{filename}___"
END_MARKER = "___DOC_END_ALL___"
MERGE_META_MARKER_TPL = "___MERGE_META_JSON_START___{json}___MERGE_META_JSON_END___"

# ------------------ filename matching utilities ------------------

def _normalize_for_match(name: str) -> str:
    """
    Lowercase, replace underscores/parentheses/dashes with spaces, collapse multiple spaces,
    convert trailing .docx -> 'docx' token for consistent token sets.
    """
    s = name.lower().strip()
    # remove duplicate whitespace
    # replace common separators with space
    s = re.sub(r'[_\(\)\[\],\-]+', ' ', s)
    # keep alnum and dot, replace other chars with space
    s = re.sub(r'[^a-z0-9\.]+', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    # unify docx extension token
    if s.endswith('.docx'):
        s = s[:-5].strip() + ' docx'
    return s

def find_file_in_source(requested_name: str) -> str:
    """
    Resolve requested_name to an actual path in SOURCE_DIR using:
      1) exact match
      2) case-insensitive exact match
      3) normalized fuzzy match
      4) partial-token best-score fuzzy match
    Returns full path to matched file or raises FileNotFoundError.
    """
    if not os.path.isdir(SOURCE_DIR):
        raise FileNotFoundError(f"Source directory not found: {SOURCE_DIR}")

    # 1) exact match (as-provided)
    candidate = os.path.join(SOURCE_DIR, requested_name)
    if os.path.exists(candidate):
        return candidate

    # 2) case-insensitive exact
    for fname in os.listdir(SOURCE_DIR):
        if fname.lower() == requested_name.lower():
            return os.path.join(SOURCE_DIR, fname)

    # 3) normalized exact match
    target_norm = _normalize_for_match(requested_name)
    files = [f for f in os.listdir(SOURCE_DIR) if not f.startswith("~$")]
    normalized_map = {f: _normalize_for_match(f) for f in files}

    for fname, norm in normalized_map.items():
        if norm == target_norm:
            return os.path.join(SOURCE_DIR, fname)

    # 4) token-overlap best scoring fallback
    target_tokens = set(target_norm.split())
    best_match = None
    best_score = 0
    for fname, norm in normalized_map.items():
        tokens = set(norm.split())
        score = len(target_tokens.intersection(tokens))
        if score > best_score:
            best_score = score
            best_match = fname

    # require a minimal overlap threshold to accept fuzzy match
    if best_match and best_score >= max(1, len(target_tokens) // 2):
        return os.path.join(SOURCE_DIR, best_match)

    # not found
    raise FileNotFoundError(
        f"Could not locate file '{requested_name}' in '{SOURCE_DIR}'. "
        f"Try using the exact filename or place the file in the Source Documents folder."
    )

# ------------------ order loading ------------------

def load_order_resolved():
    """
    Read order.json and return list of tuples (resolved_basename, fullpath) in the desired order.
    """
    if not os.path.exists(ORDER_JSON):
        raise SystemExit(f"order.json not found at {ORDER_JSON}")

    with open(ORDER_JSON, "r", encoding="utf-8") as f:
        obj = json.load(f)
    order = obj.get("order", [])
    if not order:
        raise SystemExit("order.json is empty or invalid (expect {'order':[...]}).")

    resolved = []
    seen = set()
    for idx, requested in enumerate(order, start=1):
        try:
            matched_path = find_file_in_source(requested)
            matched_name = os.path.basename(matched_path)
            # if duplicate base name already present from previous resolution, ensure uniqueness by raising
            if matched_name in seen:
                raise SystemExit(f"Duplicate filename resolved for '{requested}': '{matched_name}'. "
                                 "Ensure unique basenames in Source Documents.")
            seen.add(matched_name)
            resolved.append((matched_name, matched_path))
            print(f"[load_order] Matched '{requested}' -> '{matched_name}'")
        except FileNotFoundError as e:
            raise SystemExit(str(e))
    return resolved

# ------------------ merging ------------------

def add_hidden_marker(doc: Document, text: str):
    p = doc.add_paragraph()
    r = p.add_run(text)
    try:
        r.font.hidden = True
    except Exception:
        # fallback: marker will be visible if hidden not supported; still works for parsing
        pass

def merge_deterministic():
    files = load_order_resolved()
    if not files:
        print("No files to merge.")
        return

    meta = {
        "merge_tool": "docxcompose+deterministic_markers",
        "source_folder": "Source Documents",
        "file_count": len(files),
        "files": []
    }

    # create base from first file
    first_name, first_path = files[0]
    base = Document(first_path)
    composer = Composer(base)

    uid0 = f"DOC{1:02d}"
    add_hidden_marker(base, START_MARKER_TPL.format(uid=uid0, filename=first_name))
    meta["files"].append({"uid": uid0, "filename": first_name, "position": 0})

    # append remaining files
    for idx, (safe_name, fullpath) in enumerate(files[1:], start=2):
        base.add_section(WD_SECTION.NEW_PAGE)
        uid = f"DOC{idx:02d}"
        add_hidden_marker(base, START_MARKER_TPL.format(uid=uid, filename=safe_name))
        composer.append(Document(fullpath))
        meta["files"].append({"uid": uid, "filename": safe_name, "position": idx - 1})

    # final markers and embed JSON
    add_hidden_marker(base, END_MARKER)
    meta_json = json.dumps(meta, ensure_ascii=False)
    add_hidden_marker(base, MERGE_META_MARKER_TPL.format(json=meta_json))

    # save merged and meta
    composer.save(MERGED_OUT)
    with open(META_OUT, "w", encoding="utf-8") as mf:
        json.dump(meta, mf, indent=2, ensure_ascii=False)

    print("Merged ->", MERGED_OUT)
    print("Metadata ->", META_OUT)
    print("Deterministic UIDs used: DOC01, DOC02, ...")

# ------------------ CLI ------------------

if __name__ == "__main__":
    try:
        merge_deterministic()
    except Exception as e:
        print("Error:", e)
        sys.exit(1)
