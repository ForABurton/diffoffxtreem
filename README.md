# diffoffxtreem

**In-memory diff and deep analysis tool for Office Open XML (OPC/ZIP) files — DOCX, XLSX, PPTX, VSDX, and more.**  
Compare Word, Excel, PowerPoint, or Visio files like a pro(grammer) -- with colorized diffs, tracked change extraction, and deep structure analysis.

[![Status: Experimental](https://img.shields.io/badge/status-experimental-orange.svg)](https://github.com/)
[![Type: Personal Project](https://img.shields.io/badge/type-personal-blueviolet.svg)](https://github.com/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![Python](https://img.shields.io/badge/python-3.8%2B-blue.svg)](https://www.python.org/)

---

## 🚀 Features

`diffoffxtreem` acts like a **`git diff`** for Office or generic Open XML "productivity suite" documents, contrasting with the very different approach of converting the documents extremely lossily to some sort of text interlingua and pretending all structure didn't exist, like OCRing a PDF and running a diff or cmp on that. Beyond the baseline git style analysis on the files in the archive, there are also options to use analyzers which attempt to sift through the XML to infer human-suitable descriptions for the changes that have been made, and in some cases interact with track changes style information that may be impossible or tedious to exfiltrate from the application UI in a standardized workflow.

- 🧩 **Generic OPC/ZIP Diff** — Compare any `.zip`-based Open Packaging Convention file (Office, XPS, etc.)
- 📝 **DOCX Analysis**
  - Detects **tracked changes** (insertions, deletions)
  - Finds **untracked edits** via **RSID (Revision Session ID)** analysis
- 📊 **XLSX Analysis**
  - Compares **worksheets**, **cell values**, **formulas**, and **types**
  - Parses **revision logs** to list tracked edits with user and date
- 📽️ **PPTX Analysis**
  - Detects **added/removed slides**
  - Compares **slide text**, **notes**, and **themes**
- 🧭 **VSDX Analysis**
  - Compares **pages**, **shapes**, and **geometry**
  - Detects **view/zoom** and **metadata** changes
- 🎨 **Colorized, Git-style diffs** and **pretty-printed XML** in your terminal
- ⚡ **Fast(ish) and fully in-memory** (no decompressed temp folders littering up the joint)

---

## 🧠 Usage

### Basic diff between two Office files

```bash
diffoffxtreem old.docx new.docx --pretty --color
```

### Full deep analysis (recommended)

```bash
diffoffxtreem old.docx new.docx --full-analysis
```

This enables:
- Pretty-printed XML
- Colorized output
- Binary skip (images/fonts)
- RSID & tracked change detection (for DOCX)
- Structured sheet/slide/page comparison (XLSX/PPTX/VSDX)

---

## ⚙️ Command-Line Options

| Option | Description |
|--------|--------------|
| `--pretty` | Pretty-print XML before diffing |
| `--color` | Use colorized diff output |
| `--include-new` | Include newly added ZIP parts in the output |
| `--skip-binary` | Skip binary files (images, fonts, etc.) |
| `--verbose` | Show summary of changed/added/removed parts |
| `--docx-trackchanges` | Analyze tracked insertions/deletions |
| `--docx-rsids` | Analyze RSIDs to find untracked edits |
| `--xlsx-changes` | Deep Excel comparison (cells, formulas, etc.) |
| `--pptx-changes` | Deep PowerPoint comparison (slides, notes, themes) |
| `--vsdx-changes` | Deep Visio comparison (pages, shapes, views) |
| `--full-analysis` | Enables all analyzers and recommended options |

---

## 📘 Example Outputs

### DOCX RSID Analysis
```
=== RSID Analysis (Untracked Edits) ===
Old RSIDs: 42 unique
New RSIDs: 48 unique
+ Added RSIDs (6):
   + 00FAD4E3
   + 00FAD5B0
→ New RSIDs detected: likely untracked edits or new authoring sessions.

Elements likely edited:
  P (2 elements):
    + RSIDs: 00FAD5B0
      Paragraph style → Heading2
      Text: “Updated executive summary.”
```

### XLSX Tracked Changes
```
Tracked changes (linked to revision headers):
  - Rev 12 | 2024-03-14T09:22:10Z | Sheet 2 C4 | by Alice
      value: 100 → 250
  - Rev 13 | 2024-03-14T09:23:44Z | Sheet 2 D4 | by Bob
      formula: =SUM(C2:C3) → =SUM(C2:C4)
```

---

## 🔬 Architecture

`diffoffxtreem` uses modular analyzers for each file type:

| Class | Purpose |
|--------|----------|
| `DOCXAnalyzer` | Detects tracked/untracked text changes and RSIDs |
| `XLSXAnalyzer` | Compares cells, sheets, and revisions |
| `PPTXAnalyzer` | Compares slides, notes, and themes |
| `VSDXAnalyzer` | Compares pages, shapes, and view metadata |
| `diff_opc()` | Core OPC diff logic (ZIP content comparison) |

---

## 🧩 Supported Formats

- `.docx` — Microsoft Word  
- `.xlsx` — Microsoft Excel  
- `.pptx` — Microsoft PowerPoint  
- `.vsdx` — Microsoft Visio  
- `.xps`, `.zip` — Generic OPC archives

---

## 🛠️ Example Workflows

### Compare two Excel versions for formula or value changes
```bash
diffoffxtreem budget_v1.xlsx budget_v2.xlsx --xlsx-changes
```

### Compare two PowerPoint decks and see which slides changed
```bash
diffoffxtreem deck_old.pptx deck_new.pptx --pptx-changes
```

### Full forensic diff of Word documents
```bash
diffoffxtreem draft_v1.docx draft_v2.docx --docx-trackchanges --docx-rsids --pretty --color
```

---

## 📄 License

[MIT License](LICENSE)

---

> “When `git diff` isn’t enough — diffoffxtreem digs deep.”
