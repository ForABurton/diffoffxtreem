#!/usr/bin/env python3
"""
diffoffxtreem — In-memory diff and analysis tool for OPC/ZIP-based files (Word/DOCX diff, Excel/XLSX diff, PowerPoint/PPTX, Visio/VSDX Diff)
Diff Office Open XML Trees in Memory
Compares two Open Packaging Conventions (OPC) archives such as .docx, .xlsx,
.pptx, .vsdx, .xps, or any .zip file, and prints colorized, git-style unified
diffs of their internal parts (XML, relationships, manifests, etc.).

Example:
    diffoffxtreem old.docx new.docx --full-analysis
"""

import zipfile
import difflib
import xml.dom.minidom
import xml.etree.ElementTree as ET
import sys
import argparse
from typing import Dict, Iterable, List, Set
from collections import Counter, defaultdict


# --- ANSI colors -------------------------------------------------------------

RED   = "\033[31m"
GREEN = "\033[32m"
CYAN  = "\033[36m"
YELLOW = "\033[33m"
BOLD  = "\033[1m"
RESET = "\033[0m"


# --- Helpers -----------------------------------------------------------------

def read_zip_as_dict(path: str) -> Dict[str, bytes]:
    """Read all files from a ZIP into memory as {filename: bytes}."""
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def maybe_pretty(data: bytes, name: str, pretty: bool) -> str:
    """Decode and optionally pretty-print XML content."""
    text = data.decode("utf-8", errors="ignore")
    if pretty and name.endswith((".xml", ".rels")):
        try:
            return xml.dom.minidom.parseString(text).toprettyxml(indent="  ")
        except Exception:
            return text
    return text


def colorize_diff(diff_lines: Iterable[str], color: bool) -> Iterable[str]:
    """Yield colorized diff lines if color=True."""
    for line in diff_lines:
        if not color:
            yield line
        elif line.startswith("+") and not line.startswith("+++"):
            yield GREEN + line + RESET
        elif line.startswith("-") and not line.startswith("---"):
            yield RED + line + RESET
        elif line.startswith("@@"):
            yield CYAN + line + RESET
        else:
            yield line
            

class VSDXAnalyzer:
    """
    Analyze and compare Visio (.vsdx) diagrams.
    Detects added/removed pages, shape geometry and text changes,
    and compares page/window view metadata (scale, center, etc.).
    """

    NS = {"v": "http://schemas.microsoft.com/office/visio/2012/main"}

    def __init__(self, path):
        self.path = path
        self.pages = self._load_pages()
        self.page_metadata = self._load_page_metadata()
        self.window_info = self._load_windows()

    # -------------------------------------------------------------------------
    # Internal loaders
    # -------------------------------------------------------------------------
    def _load_pages(self):
        pages = {}
        with zipfile.ZipFile(self.path, "r") as z:
            for name in z.namelist():
                if name.startswith("visio/pages/page") and name.endswith(".xml"):
                    try:
                        xml = ET.fromstring(z.read(name))
                        pages[name] = self._parse_page(xml)
                    except Exception:
                        pass
        return pages

    def _parse_page(self, xml_root):
        shapes = {}
        for s in xml_root.findall(".//v:Shape", self.NS):
            sid = s.attrib.get("ID")
            text = "".join(t.text or "" for t in s.findall(".//v:Text", self.NS)).strip()
            cells = {c.attrib["N"]: c.attrib.get("V") for c in s.findall(".//v:Cell", self.NS)}
            shapes[sid] = {"text": text, "cells": cells}
        return shapes

    def _load_page_metadata(self):
        """Extract per-page metadata (name, scale, center, etc.) from visio/pages/pages.xml."""
        metadata = {}
        with zipfile.ZipFile(self.path, "r") as z:
            if "visio/pages/pages.xml" not in z.namelist():
                return metadata
            xml = ET.fromstring(z.read("visio/pages/pages.xml"))
            for page in xml.findall(".//v:Page", self.NS):
                pid = page.attrib.get("ID")
                attrs = {k: v for k, v in page.attrib.items()}
                metadata[pid] = attrs
        return metadata

    def _load_windows(self):
        """Extract window layout/view information from visio/windows.xml."""
        windows = {}
        with zipfile.ZipFile(self.path, "r") as z:
            if "visio/windows.xml" not in z.namelist():
                return windows
            xml = ET.fromstring(z.read("visio/windows.xml"))
            for w in xml.findall(".//v:Window", self.NS):
                wid = w.attrib.get("ID")
                attrs = {k: v for k, v in w.attrib.items()}
                windows[wid] = attrs
        return windows

    # -------------------------------------------------------------------------
    # Comparison logic
    # -------------------------------------------------------------------------
    def compare_to(self, other):
        results = defaultdict(list)

        # 1. Compare page structure and shapes
        all_pages = sorted(set(self.pages) | set(other.pages))
        for p in all_pages:
            a, b = self.pages.get(p), other.pages.get(p)
            if not a and b:
                results["added_pages"].append(p)
            elif a and not b:
                results["removed_pages"].append(p)
            elif a and b:
                results["changed_pages"].append((p, self._compare_page(a, b)))

        # 2. Compare page-level metadata (view scale, centers, etc.)
        results["page_metadata_changes"] = self._compare_dicts(
            self.page_metadata, other.page_metadata, "Page"
        )

        # 3. Compare window/view configuration
        results["window_changes"] = self._compare_dicts(
            self.window_info, other.window_info, "Window"
        )

        return results

    def _compare_page(self, a, b):
        diffs = []
        all_shapes = sorted(set(a) | set(b))
        for sid in all_shapes:
            sa, sb = a.get(sid), b.get(sid)
            if not sa:
                diffs.append(f"Added shape {sid}: “{sb['text']}”")
                continue
            if not sb:
                diffs.append(f"Removed shape {sid}: “{sa['text']}”")
                continue

            changes = []
            for key in ["PinX", "PinY", "Width", "Height"]:
                va, vb = sa["cells"].get(key), sb["cells"].get(key)
                if va != vb:
                    changes.append(f"{key} {va} → {vb}")

            if sa["text"] != sb["text"]:
                changes.append(f"Text “{sa['text']}” → “{sb['text']}”")

            if changes:
                diffs.append(f"Shape {sid} changed: " + ", ".join(changes))
        return diffs

    def _compare_dicts(self, a, b, label):
        diffs = []
        all_keys = sorted(set(a) | set(b))
        for k in all_keys:
            if k not in a:
                diffs.append(f"Added {label} {k}: {b[k]}")
                continue
            if k not in b:
                diffs.append(f"Removed {label} {k}: {a[k]}")
                continue
            # Compare attribute-by-attribute
            for key in sorted(set(a[k]) | set(b[k])):
                va, vb = a[k].get(key), b[k].get(key)
                if va != vb:
                    diffs.append(f"{label} {k} {key}: {va} → {vb}")
        return diffs

    # -------------------------------------------------------------------------
    # Output
    # -------------------------------------------------------------------------
    def print_report(self, results, color=True):
        BOLD = "\033[1m" if color else ""
        RESET = "\033[0m" if color else ""
        GREEN = "\033[32m" if color else ""
        RED = "\033[31m" if color else ""
        CYAN = "\033[36m" if color else ""

        if results.get("added_pages"):
            print(f"\n{GREEN}Added pages:{RESET}")
            for p in results["added_pages"]:
                print(f"  + {p}")
        if results.get("removed_pages"):
            print(f"\n{RED}Removed pages:{RESET}")
            for p in results["removed_pages"]:
                print(f"  - {p}")

        for p, diffs in results.get("changed_pages", []):
            if not diffs:
                continue
            print(f"\n{BOLD}{CYAN}Changes in {p}:{RESET}")
            for d in diffs:
                if "Added" in d:
                    print(GREEN + "  + " + d + RESET)
                elif "Removed" in d:
                    print(RED + "  - " + d + RESET)
                else:
                    print("    " + d)

        if results.get("page_metadata_changes"):
            print(f"\n{BOLD}{CYAN}Page metadata differences:{RESET}")
            for d in results["page_metadata_changes"]:
                print("    " + d)

        if results.get("window_changes"):
            print(f"\n{BOLD}{CYAN}Window/view differences:{RESET}")
            for d in results["window_changes"]:
                print("    " + d)




class PPTXAnalyzer:
    """
    Analyze and compare slides, text, shapes, and relationships in PPTX files.
    Detects added/removed slides, changed text, formatting, and themes.
    """

    NS = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    }

    def __init__(self, path):
        self.path = path
        self.slides = self._load_slides()
        self.slide_text = {s: self.extract_text(root) for s, root in self.slides.items()}
        self.themes = self._load_themes()
        self.notes = self._load_notes()

    # --------------------------------------------------------------------------
    # --- Loaders --------------------------------------------------------------

    def _load_slides(self):
        """Load slide XML roots."""
        slides = {}
        with zipfile.ZipFile(self.path, "r") as z:
            for name in z.namelist():
                if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                    try:
                        slides[name] = ET.fromstring(z.read(name))
                    except Exception:
                        pass
        return slides

    def _load_themes(self):
        """Extract theme definitions."""
        themes = {}
        with zipfile.ZipFile(self.path, "r") as z:
            for name in z.namelist():
                if name.startswith("ppt/theme/") and name.endswith(".xml"):
                    try:
                        themes[name] = ET.fromstring(z.read(name))
                    except Exception:
                        pass
        return themes

    def _load_notes(self):
        """Extract slide notes (if any)."""
        notes = {}
        with zipfile.ZipFile(self.path, "r") as z:
            for name in z.namelist():
                if name.startswith("ppt/notesSlides/notesSlide") and name.endswith(".xml"):
                    try:
                        root = ET.fromstring(z.read(name))
                        notes[name] = self.extract_text(root)
                    except Exception:
                        pass
        return notes

    # --------------------------------------------------------------------------
    # --- Extractors -----------------------------------------------------------

    def extract_text(self, slide_root):
        """Extract visible text from a slide XML element tree."""
        texts = []
        for elem in slide_root.iter():
            if elem.tag.endswith("}t"):  # text run
                t = (elem.text or "").strip()
                if t:
                    texts.append(t)
        return texts

    # --------------------------------------------------------------------------
    # --- Comparison -----------------------------------------------------------

    def compare_to(self, other):
        """Compare slides, themes, and notes between two PPTXAnalyzer instances."""
        results = defaultdict(list)

        # --- Slide-level existence
        all_slides = sorted(set(self.slides) | set(other.slides))
        for name in all_slides:
            a = self.slide_text.get(name, [])
            b = other.slide_text.get(name, [])
            if not a and b:
                results["added_slides"].append(name)
            elif a and not b:
                results["removed_slides"].append(name)
            elif a != b:
                diff = self._diff_text(a, b)
                results["changed_slides"].append((name, diff))

        # --- Notes
        all_notes = sorted(set(self.notes) | set(other.notes))
        for name in all_notes:
            a = self.notes.get(name, [])
            b = other.notes.get(name, [])
            if a != b:
                results["changed_notes"].append((name, self._diff_text(a, b)))

        # --- Themes
        if len(self.themes) != len(other.themes):
            results["theme_diff"] = ["Theme count or content changed."]

        return results

    def _diff_text(self, old_texts, new_texts):
        """Compute textual differences between slide text lists."""
        import difflib
        diff = list(difflib.unified_diff(
            old_texts, new_texts, lineterm="", fromfile="old", tofile="new"
        ))
        return diff

    # --------------------------------------------------------------------------
    # --- Reporting ------------------------------------------------------------

    def print_report(self, results, color=True):
        """Human-readable diff summary."""
        BOLD = "\033[1m" if color else ""
        RESET = "\033[0m" if color else ""
        GREEN = "\033[32m" if color else ""
        RED = "\033[31m" if color else ""
        CYAN = "\033[36m" if color else ""
        YELLOW = "\033[33m" if color else ""

        if results.get("added_slides"):
            print(f"\n{GREEN}Added slides:{RESET}")
            for s in results["added_slides"]:
                print(f"  + {s}")

        if results.get("removed_slides"):
            print(f"\n{RED}Removed slides:{RESET}")
            for s in results["removed_slides"]:
                print(f"  - {s}")

        for name, diff in results.get("changed_slides", []):
            print(f"\n{BOLD}{CYAN}Changed slide:{RESET} {name}")
            for line in diff:
                if line.startswith("+") and not line.startswith("+++"):
                    print(GREEN + line + RESET)
                elif line.startswith("-") and not line.startswith("---"):
                    print(RED + line + RESET)
                else:
                    print(line)

        for name, diff in results.get("changed_notes", []):
            print(f"\n{BOLD}Changed notes:{RESET} {name}")
            for line in diff:
                if line.startswith("+"):
                    print(GREEN + line + RESET)
                elif line.startswith("-"):
                    print(RED + line + RESET)
                else:
                    print(line)

        if results.get("theme_diff"):
            print(f"\n{YELLOW}Theme differences detected:{RESET}")
            for msg in results["theme_diff"]:
                print("  ⚠ " + msg)
 

# --- XLSX Analyzer -----------------------------------------------------------          
            

class XLSXAnalyzer:
    """
    Analyze and compare worksheets, track changes, and structural differences in XLSX files.
    """

    NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

    def __init__(self, path):
        self.path = path
        self.sheets = self._load_sheets()
        self.shared_strings = self._load_shared_strings()
        self.changes = self._load_tracked_changes()
        self.sheet_metadata = self._load_sheet_metadata()

    # --------------------------------------------------------------------------
    # --- Loaders --------------------------------------------------------------

    def _load_sheets(self):
        """Load worksheet XML roots."""
        sheets = {}
        with zipfile.ZipFile(self.path, "r") as z:
            for name in z.namelist():
                if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                    try:
                        sheets[name] = ET.fromstring(z.read(name))
                    except Exception:
                        pass
        return sheets

    def _load_shared_strings(self):
        """Map shared string table indexes to text values."""
        strings = []
        with zipfile.ZipFile(self.path, "r") as z:
            try:
                root = ET.fromstring(z.read("xl/sharedStrings.xml"))
                for si in root.findall(".//main:si", self.NS):
                    text_elems = si.findall(".//main:t", self.NS)
                    full_text = "".join(t.text or "" for t in text_elems)
                    strings.append(full_text)
            except KeyError:
                pass
        return strings

    def _load_sheet_metadata(self):
        """Extract sheet names and relationships (from workbook.xml)."""
        meta = {}
        with zipfile.ZipFile(self.path, "r") as z:
            try:
                root = ET.fromstring(z.read("xl/workbook.xml"))
                for sheet in root.findall(".//main:sheet", self.NS):
                    sid = sheet.attrib.get("sheetId")
                    name = sheet.attrib.get("name")
                    rid = sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                    meta[name] = {"sheetId": sid, "rId": rid}
            except KeyError:
                pass
        return meta

    def _load_tracked_changes(self):
        """
        Parse Excel revision headers and logs, linking each rId to the user and time.
        Returns a list of structured change records with author attribution.
        """
        import re
        changes = []
        headers = {}
        core_author = None

        # --- Pull fallback author from core.xml ---
        try:
            with zipfile.ZipFile(self.path, "r") as z:
                core = ET.fromstring(z.read("docProps/core.xml"))
                ns = {"dc": "http://purl.org/dc/elements/1.1/"}
                core_author = (core.findtext("dc:creator", namespaces=ns) or "").strip()
        except Exception:
            pass

        with zipfile.ZipFile(self.path, "r") as z:
            # --- 1. Build mapping of revision ranges to users and timestamps ---
            try:
                hdr_root = ET.fromstring(z.read("xl/revisions/revisionHeaders.xml"))
                for hdr in hdr_root.findall(".//main:header", self.NS):
                    rid_attr = hdr.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                    min_rid = int(hdr.attrib.get("minRId", "0"))
                    max_rid = int(hdr.attrib.get("maxRId", "0"))
                    user = hdr.attrib.get("userName", "").strip() or core_author or "Unknown"
                    date = hdr.attrib.get("dateTime", "")
                    for rid in range(min_rid, max_rid + 1):
                        headers[str(rid)] = {"user": user, "date": date, "header": rid_attr}
            except KeyError:
                pass

            # --- 2. Parse revision logs and link each rcc to its header ---
            for name in z.namelist():
                if not re.match(r"xl/revisions/revisionLog\d+\.xml", name):
                    continue
                try:
                    root = ET.fromstring(z.read(name))
                except Exception:
                    continue

                for rcc in root.findall(".//main:rcc", self.NS):
                    rid = rcc.attrib.get("rId")
                    meta = headers.get(rid, {})
                    sheet_id = rcc.attrib.get("sId")
                    user = meta.get("user", core_author or "Unknown")
                    date = meta.get("date", "")

                    def get_text(cell):
                        if cell is None:
                            return None
                        v = cell.find("main:v", self.NS)
                        if v is not None and v.text:
                            return v.text
                        is_elem = cell.find("main:is", self.NS)
                        if is_elem is not None:
                            return "".join(t.text or "" for t in is_elem.findall(".//main:t", self.NS))
                        return None

                    def get_formula(cell):
                        if cell is None:
                            return None
                        f = cell.find("main:f", self.NS)
                        return f.text if f is not None else None

                    oc, nc = rcc.find("main:oc", self.NS), rcc.find("main:nc", self.NS)
                    old_val, new_val = get_text(oc), get_text(nc)
                    old_fml, new_fml = get_formula(oc), get_formula(nc)
                    ref = (oc.attrib.get("r") if oc is not None else nc.attrib.get("r", ""))

                    changes.append({
                        "sheetId": sheet_id,
                        "ref": ref,
                        "user": user,
                        "date": date,
                        "old_value": old_val,
                        "new_value": new_val,
                        "old_formula": old_fml,
                        "new_formula": new_fml,
                        "part": name,
                        "rId": rid,
                    })
        return changes



    # --------------------------------------------------------------------------
    # --- Cell extraction and decoding ----------------------------------------

    def extract_cells(self, sheet_root):
        """Return {cell_ref: (formula, value, type)} for one worksheet."""
        cells = {}
        for c in sheet_root.findall(".//main:c", self.NS):
            ref = c.attrib.get("r")
            t = c.attrib.get("t", "n")
            f_elem = c.find("main:f", self.NS)
            v_elem = c.find("main:v", self.NS)
            is_elem = c.find("main:is", self.NS)

            val = None
            # handle standard <v> values
            if v_elem is not None and v_elem.text is not None:
                val = v_elem.text
            # handle inline strings <is><t>...</t></is>
            elif is_elem is not None:
                text_parts = [t_elem.text or "" for t_elem in is_elem.findall(".//main:t", self.NS)]
                val = "".join(text_parts)

            if t == "s" and val is not None:
                # shared string reference
                try:
                    val = self.shared_strings[int(val)]
                except (ValueError, IndexError):
                    pass

            formula = f_elem.text if f_elem is not None else None
            cells[ref] = (formula, val, t)
        return cells

    # --------------------------------------------------------------------------
    # --- Comparison ----------------------------------------------------------

    def compare_to(self, other):
        """Compare two XLSXAnalyzer instances; return structured diff report."""
        results = defaultdict(list)

        # --- Sheet-level existence check
        all_sheets = sorted(set(self.sheets) | set(other.sheets))
        for sheet_name in all_sheets:
            a = self.sheets.get(sheet_name)
            b = other.sheets.get(sheet_name)
            if not a and b:
                results["added_sheets"].append(sheet_name)
                continue
            if a and not b:
                results["removed_sheets"].append(sheet_name)
                continue

            diff = self._diff_sheet(sheet_name, a, b)
            if diff:
                results["changed_sheets"].append((sheet_name, diff))

        # --- Compare metadata (sheet renames or additions)
        old_names = set(self.sheet_metadata)
        new_names = set(other.sheet_metadata)
        renamed = old_names ^ new_names
        if renamed:
            results["sheet_metadata_diff"] = list(renamed)

        # --- Compare tracked changes
        if other.changes:
            results["tracked_changes"].extend(other.changes)

        return results

    def _diff_sheet(self, name, sheet_a, sheet_b):
        """Return a list of cell-level changes."""
        a_cells = self.extract_cells(sheet_a)
        b_cells = self.extract_cells(sheet_b)
        diff = []

        all_refs = sorted(set(a_cells) | set(b_cells))
        for r in all_refs:
            a = a_cells.get(r)
            b = b_cells.get(r)
            if a == b:
                continue
            if not a:
                diff.append((r, "added", None, b))
            elif not b:
                diff.append((r, "removed", a, None))
            else:
                changes = []
                if a[0] != b[0]:
                    changes.append(f"formula: {a[0]} → {b[0]}")
                if a[1] != b[1]:
                    changes.append(f"value: {a[1]} → {b[1]}")
                if a[2] != b[2]:
                    changes.append(f"type: {a[2]} → {b[2]}")
                diff.append((r, "modified", changes))
        return diff

    # --------------------------------------------------------------------------
    # --- Reporting ------------------------------------------------------------

    def print_report(self, results, color=True):
        """Human-readable summary."""
        BOLD = "\033[1m" if color else ""
        RESET = "\033[0m" if color else ""
        GREEN = "\033[32m" if color else ""
        RED = "\033[31m" if color else ""
        YELLOW = "\033[33m" if color else ""
        CYAN = "\033[36m" if color else ""

        if results.get("added_sheets"):
            print(f"\n{GREEN}Added sheets:{RESET}")
            for s in results["added_sheets"]:
                print(f"  + {s}")
        if results.get("removed_sheets"):
            print(f"\n{RED}Removed sheets:{RESET}")
            for s in results["removed_sheets"]:
                print(f"  - {s}")

        for sname, diff in results.get("changed_sheets", []):
            print(f"\n{BOLD}{CYAN}Sheet:{RESET} {sname}")
            for entry in diff:
                ref, kind, *rest = entry
                if kind == "added":
                    print(f"  {GREEN}+ {ref}:{RESET} {rest[1]}")
                elif kind == "removed":
                    print(f"  {RED}- {ref}:{RESET} {rest[0]}")
                else:
                    changes = ", ".join(rest[0])
                    print(f"  {YELLOW}~ {ref}:{RESET} {changes}")

        if results.get("sheet_metadata_diff"):
            print(f"\n{BOLD}Sheet metadata differences:{RESET}")
            for s in results["sheet_metadata_diff"]:
                print(f"  {YELLOW}⚠ {s}{RESET}")

        if results.get("tracked_changes"):
            print(f"\n{BOLD}Tracked changes (linked to revision headers):{RESET}")
            for ch in sorted(results["tracked_changes"], key=lambda c: int(c.get("rId", 0))):
                sheet = ch.get("sheetId", "?")
                cell = ch.get("ref", "?")
                user = ch.get("user", "Unknown")
                date = ch.get("date", "")
                rid = ch.get("rId", "")
                print(f"  - Rev {rid} | {date} | Sheet {sheet} {cell} | by {user}")
                if ch.get("old_value") != ch.get("new_value"):
                    print(f"      value: {ch['old_value']} → {ch['new_value']}")
                if ch.get("old_formula") != ch.get("new_formula"):
                    print(f"      formula: {ch['old_formula']} → {ch['new_formula']}")






# --- DOCX Analyzer -----------------------------------------------------------

class DOCXAnalyzer:
    """Analyze tracked and untracked changes in DOCX files."""

    NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    def __init__(self, path: str):
        self.path = path
        with open(path, "rb") as f:
            self.docx_bytes = f.read()
        self.changes = []
        self.rsids_declared: Set[str] = set()
        self.rsids_used: Set[str] = set()

    def _get_xml(self, z: zipfile.ZipFile, name: str) -> ET.Element:
        try:
            data = z.read(name)
            return ET.fromstring(data)
        except Exception:
            return None

    # --- Tracked change analyzer ---
    def analyze_tracked_changes(self):
        """Collect tracked insertions/deletions."""
        import io
        with zipfile.ZipFile(io.BytesIO(self.docx_bytes)) as z:
            if "word/document.xml" not in z.namelist():
                return []
            root = self._get_xml(z, "word/document.xml")
            if root is None:
                return []

            for ins in root.findall(".//w:ins", self.NS):
                text = "".join(t.text or "" for t in ins.findall(".//w:t", self.NS))
                self.changes.append({
                    "type": "insert",
                    "author": ins.attrib.get(f"{{{self.NS['w']}}}author", "Unknown"),
                    "date": ins.attrib.get(f"{{{self.NS['w']}}}date", ""),
                    "text": text.strip()
                })
            for dele in root.findall(".//w:del", self.NS):
                text = "".join(t.text or "" for t in dele.findall(".//w:delText", self.NS))
                self.changes.append({
                    "type": "delete",
                    "author": dele.attrib.get(f"{{{self.NS['w']}}}author", "Unknown"),
                    "date": dele.attrib.get(f"{{{self.NS['w']}}}date", ""),
                    "text": text.strip()
                })
        return self.changes

    def print_tracked_summary(self, color=True):
        """Print a readable summary of tracked changes."""
        if not self.changes:
            print("(No tracked changes found.)")
            return

        print("\n" + BOLD + "=== Tracked Changes Summary ===" + RESET)
        for c in self.changes:
            clr = GREEN if c["type"] == "insert" else RED
            if color:
                print(f"{clr}{c['type'].upper():<7}{RESET} "
                      f"{c['author']} @ {c['date']}: {c['text']}")
            else:
                print(f"{c['type'].upper():<7} {c['author']} @ {c['date']}: {c['text']}")

    # --- RSID analyzer ---
    def extract_rsids(self):
        """Extract RSIDs declared and used in document.xml and settings.xml."""
        import io
        with zipfile.ZipFile(io.BytesIO(self.docx_bytes)) as z:
            if "word/settings.xml" in z.namelist():
                settings = self._get_xml(z, "word/settings.xml")
                if settings is not None:
                    for e in settings.findall(".//w:rsid", self.NS):
                        val = e.attrib.get(f"{{{self.NS['w']}}}val")
                        if val:
                            self.rsids_declared.add(val)
            if "word/document.xml" in z.namelist():
                doc = self._get_xml(z, "word/document.xml")
                if doc is not None:
                    for elem in doc.iter():
                        for k, v in elem.attrib.items():
                            if "rsid" in k:
                                self.rsids_used.add(v)
        return self.rsids_declared | self.rsids_used

    def locate_new_rsids(self, old_analyzer: "DOCXAnalyzer") -> List[dict]:
        """Find elements that contain new RSIDs not in the old document, with change hints."""
        import io
        old_rsids = old_analyzer.extract_rsids()
        new_rsids = (self.rsids_declared | self.rsids_used) - old_rsids
        results = []

        with zipfile.ZipFile(io.BytesIO(self.docx_bytes)) as z:
            if "word/document.xml" not in z.namelist():
                return results
            root = self._get_xml(z, "word/document.xml")
            if root is None:
                return results

            for elem in root.iter():
                elem_rsids = {v for k, v in elem.attrib.items() if "rsid" in k}
                if not elem_rsids & new_rsids:
                    continue

                tag = elem.tag.split("}")[-1].upper()
                snippet = "".join(t.text or "" for t in elem.findall(".//w:t", self.NS)).strip()

                # Guess what kind of change it is
                msg = "Content changed"
                if tag == "P":
                    style = elem.find(".//w:pPr/w:pStyle", self.NS)
                    if style is not None:
                        key = f"{{{self.NS['w']}}}val"
                        msg = f"Paragraph style → {style.attrib.get(key)}"
                elif tag == "R":
                    if elem.find(".//w:rPr", self.NS) is not None:
                        rpr = elem.find(".//w:rPr", self.NS)
                        subprops = [c.tag.split('}')[-1] for c in list(rpr)]
                        if subprops:
                            msg = f"Run properties changed: {', '.join(subprops)}"
                        else:
                            msg = "Run formatting changed"
                    elif snippet:
                        msg = "Run text changed"
                elif tag == "TBL":
                    msg = "Table structure modified"
                elif tag == "TR":
                    msg = "Table row modified"
                elif tag == "TC":
                    msg = "Table cell content changed"
                elif tag == "NUMPR":
                    msg = "List numbering properties changed"

                results.append({
                    "tag": tag,
                    "rsids": sorted(elem_rsids),
                    "message": msg,
                    "snippet": snippet
                })
        return results


    def summarize_rsid_diff(self, old_analyzer: "DOCXAnalyzer", color=True):
        """Compare RSID sets and print detailed RSID-based element analysis."""
        old = old_analyzer.extract_rsids()
        new = self.extract_rsids()
        added = new - old
        removed = old - new

        print("\n" + BOLD + "=== RSID Analysis (Untracked Edits) ===" + RESET)
        print(f"Old RSIDs: {len(old)} unique")
        print(f"New RSIDs: {len(new)} unique")

        if added:
            print(f"{(GREEN if color else '')}+ Added RSIDs ({len(added)}):{RESET if color else ''}")
            for r in sorted(added):
                print(f"   + {r}")
        if removed:
            print(f"{(RED if color else '')}- Removed RSIDs ({len(removed)}):{RESET if color else ''}")
            for r in sorted(removed):
                print(f"   - {r}")

        if not added and not removed:
            print("→ No RSID differences detected (same editing sessions).")
            return
        elif added and not removed:
            print("\n→ New RSIDs detected: likely untracked edits or new authoring sessions.")
        elif removed and not added:
            print("\n→ Only RSIDs removed: likely cleanup, merge, or save-as normalization.")
        else:
            print("\n→ RSIDs both added and removed: mixed new edits and cleanup.")

        # Enhanced contextual reporting
        hits = self.locate_new_rsids(old_analyzer)
        if hits:
            print(f"\n{BOLD}Elements likely edited (based on new RSIDs):{RESET}")
            grouped = {}
            for h in hits:
                grouped.setdefault(h["tag"].upper(), []).append(h)

            for tag, elems in sorted(grouped.items()):
                print(f"\n  {CYAN if color else ''}{tag}{RESET} ({len(elems)} elements):")
                for e in elems:
                    rsid_str = ", ".join(e["rsids"])
                    print(f"    {(GREEN if color else '')}+ RSIDs:{RESET if color else ''} {rsid_str}")
                    msg = e["message"]
                    if msg.startswith("Paragraph style"):
                        msg = f"{CYAN}{msg}{RESET}" if color else msg
                    elif msg.startswith("Run properties"):
                        msg = f"{YELLOW}{msg}{RESET}" if color else msg
                    elif msg.startswith("Content") or msg.startswith("Run text"):
                        msg = f"{GREEN}{msg}{RESET}" if color else msg
                    elif "Table" in msg or "List" in msg:
                        msg = f"{CYAN}{msg}{RESET}" if color else msg
                    print(f"      {msg}")
                    if e["snippet"]:
                        print(f"      Text: {e['snippet']}")
        else:
            print("(No elements with new RSIDs detected.)")


# --- Diff Logic --------------------------------------------------------------
def diff_opc(file1: str, file2: str, pretty=False, color=False,
             include_rels=False, verbose=False, only_changed=False,
             docx_trackchanges=False, docx_rsids=False,
             xlsx_changes=False, pptx_changes=False,
             vsdx_changes=False, include_new=False,
             skip_binary=False):
    """Compute and print diffs for changed files inside two OPC/ZIP archives."""
    z1, z2 = read_zip_as_dict(file1), read_zip_as_dict(file2)
    all_names = sorted(set(z1) | set(z2))
    changed, added, removed = [], [], []

    for name in all_names:
        in1, in2 = name in z1, name in z2
        if in1 and in2 and z1[name] != z2[name]:
            changed.append(name)
        elif in2 and not in1:
            added.append(name)
        elif in1 and not in2:
            removed.append(name)

    if verbose:
        print(BOLD + f"Comparing {file1} ↔ {file2}" + RESET)
        if changed:
            print(f"{CYAN}Changed:{RESET}")
            for n in changed:
                print(f"  • {n}")
        if added:
            print(f"{GREEN}Added:{RESET}")
            for n in added:
                print(f"  + {n}")
        if removed:
            print(f"{RED}Removed:{RESET}")
            for n in removed:
                print(f"  - {n}")
        print()

    if not (changed or added or removed):
        print("No differences found.")
        return

    # Determine which files to show diffs for
    if only_changed:
        targets = changed
    elif include_new:
        targets = changed + added
    else:
        targets = changed

    def is_binary(data, name):
        """Heuristic to detect binary (non-text) data."""
        # Common binary file extensions in Office containers
        binary_exts = (
            ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".wmf", ".emf",
            ".bin", ".svgz", ".ico", ".tif", ".tiff", ".otf", ".ttf"
        )
        if any(name.lower().endswith(ext) for ext in binary_exts):
            return True
        # Non-extension-based heuristic
        sample = data[:512]
        if b"\x00" in sample or not sample:
            return True
        try:
            sample.decode("utf-8")
        except UnicodeDecodeError:
            return True
        return False

    for name in targets:
        in1, in2 = name in z1, name in z2
        if not include_rels and name.endswith(".rels"):
            continue

        # skip binary
        if skip_binary:
            data1 = z1[name] if in1 else b""
            data2 = z2[name] if in2 else b""
            if is_binary(data1, name) or is_binary(data2, name):
                if verbose:
                    print(f"(skipped binary file {name})")
                continue

        # --- include newly added parts if requested ---
        if include_new and in2 and not in1:
            print("\n" + BOLD + f"=== New part: {name} ===" + RESET)
            text = maybe_pretty(z2[name], name, pretty)
            print(GREEN + text + RESET if color else text)
            continue

        if not (in1 and in2):
            continue

        t1 = maybe_pretty(z1[name], name, pretty)
        t2 = maybe_pretty(z2[name], name, pretty)
        if t1 == t2:
            continue

        print("\n" + BOLD + f"=== Diff for {name} ===" + RESET)
        diff = difflib.unified_diff(
            t1.splitlines(),
            t2.splitlines(),
            fromfile=f"{file1}:{name}",
            tofile=f"{file2}:{name}",
            lineterm=""
        )
        for line in colorize_diff(diff, color):
            print(line)

    # --- DOCX-specific analyzer ---
    if file1.lower().endswith(".docx") and file2.lower().endswith(".docx"):
        if docx_trackchanges or docx_rsids:
            print()
            print(BOLD + "Running DOCX analysis…" + RESET)
            a1, a2 = DOCXAnalyzer(file1), DOCXAnalyzer(file2)

            if docx_trackchanges:
                a2.analyze_tracked_changes()
                print(f"\n{BOLD}Tracked changes in {file2}:{RESET}")
                a2.print_tracked_summary(color=color)

            if docx_rsids:
                a2.summarize_rsid_diff(a1, color=color)

    # --- XLSX-specific analyzer ---
    if file1.lower().endswith(".xlsx") and file2.lower().endswith(".xlsx") and xlsx_changes:
        print()
        print(BOLD + "Running XLSX analysis…" + RESET)
        a1 = XLSXAnalyzer(file1)
        a2 = XLSXAnalyzer(file2)
        results = a1.compare_to(a2)
        a2.print_report(results, color=color)

    # --- PPTX-specific analyzer ---
    if file1.lower().endswith(".pptx") and file2.lower().endswith(".pptx") and pptx_changes:
        print()
        print(BOLD + "Running PPTX analysis…" + RESET)
        a1 = PPTXAnalyzer(file1)
        a2 = PPTXAnalyzer(file2)
        results = a1.compare_to(a2)
        a2.print_report(results, color=color)

    # --- VSDX-specific analyzer ---
    if file1.lower().endswith(".vsdx") and file2.lower().endswith(".vsdx") and vsdx_changes:
        print()
        print(BOLD + "Running VSDX analysis…" + RESET)
        a1 = VSDXAnalyzer(file1)
        a2 = VSDXAnalyzer(file2)
        results = a1.compare_to(a2)
        a2.print_report(results, color=color)




# --- CLI ---------------------------------------------------------------------

def main(argv=None):
    p = argparse.ArgumentParser(
        description="Diff the internal XML/text content of two OPC/ZIP archives in memory."
    )
    p.add_argument("old", help="Path to the old OPC/ZIP file (e.g. old.docx)")
    p.add_argument("new", help="Path to the new OPC/ZIP file (e.g. new.docx)")
    p.add_argument("--include-new", action="store_true",
                   help="Include newly added ZIP parts (e.g. revision logs) in diff output")

    p.add_argument("-p", "--pretty", action="store_true",
                   help="Pretty-print XML before diffing (recommended)")
    p.add_argument("-c", "--color", action="store_true",
                   help="Use colorized diff output")
    p.add_argument("-r", "--include-rels", action="store_true",
                   help="Include .rels relationship files in the diff output")
    p.add_argument("-v", "--verbose", action="store_true",
                   help="Show summary of added/changed/removed parts")
    p.add_argument("--only-changed", action="store_true",
                   help="Only diff files whose binary contents differ")
    p.add_argument("--skip-binary", action="store_true",
                   help="Skip printing binary files (e.g. images, fonts, EMF/WMF) in diff output")

    # Structured analyzers
    p.add_argument("--docx-trackchanges", action="store_true",
                   help="Analyze tracked changes (insertions/deletions) if both files are .docx")
    p.add_argument("--docx-rsids", action="store_true",
                   help="Detect untracked edits via RSID analysis (Word session IDs)")
    p.add_argument("--xlsx-changes", action="store_true",
                   help="Perform structured XLSX comparison (cells, sheets, formulas, tracked changes)")
    p.add_argument("--pptx-changes", action="store_true",
                   help="Perform structured PPTX comparison (slides, text, notes, themes)")
    p.add_argument("--vsdx-changes", action="store_true",
                   help="Perform structured VSDX comparison (pages, shapes, geometry, view settings)")

    p.add_argument("--full-analysis", action="store_true",
                   help="Enable all analyzers and recommended options for complete deep diff")

    args = p.parse_args(argv)

    # --- Handle full-analysis shortcut ---
    if args.full_analysis:
        args.pretty = True
        args.color = True
        args.include_new = True
        args.verbose = True
        args.skip_binary = True
        args.docx_trackchanges = True
        args.docx_rsids = True
        args.xlsx_changes = True
        args.pptx_changes = True
        args.vsdx_changes = True

    diff_opc(
        file1=args.old,
        file2=args.new,
        pretty=args.pretty,
        color=args.color,
        include_rels=args.include_rels,
        verbose=args.verbose,
        only_changed=args.only_changed,
        docx_trackchanges=args.docx_trackchanges,
        docx_rsids=args.docx_rsids,
        xlsx_changes=args.xlsx_changes,
        pptx_changes=args.pptx_changes,
        vsdx_changes=args.vsdx_changes,
        include_new=args.include_new,
        skip_binary=args.skip_binary,
    )


if __name__ == "__main__":
    main()



