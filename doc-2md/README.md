# doc-2md

Claude skill that converts Word files (`.doc`, `.docx`) to lean Markdown **with scripts only**. Claude never reads or re-types the document: it runs one command and relays a one-line summary.

## Usage
Ask Claude (this project folder selected):
- "convert `C:\Docs\spec.docx` to md"
- "doc-2md all Word files in `C:\Users\me\Downloads\reports`"
- "make markdown from these two: `a.doc`, `b.docx`, and show me the outline"

Or run it directly:
```
python -X utf8 -I skill\scripts\doc2md.py <file|folder|glob>... [flags]
```
Output goes to `doc-2md\target-docs\<name>.md` (name = source name with `\ / : * ? " < > | # % &` removed, spaces → `_`, max 80 chars; a `.doc`/`.docx` pair with the same name gets `-doc`/`-docx` appended).

Example output line (one per file):
```
OK Benchmark Approach.docx -> ...\target-docs\Benchmark_Approach.md | 646 words ~1.0k tok | H:9 T:2 L:8 I:1 | warn: merged cells x1 L63-70
```
`OK` converted · `cached` unchanged since last run · `DEGRADED` text-only via antiword · `FAIL` with reason. `H/T/L/I` = headings / tables / list items / images. Warnings carry line ranges so a fix (if wanted) reads only those lines.

## Flags
| Flag | Effect |
|---|---|
| `-o DIR` | output folder (default `doc-2md\target-docs`; env `DOC2MD_OUT` also works) |
| `--outline` | print heading tree with line numbers and ~tokens per section |
| `--images mark\|none\|extract` | `![image-N]()` placeholders (default) / omit / save to `<name>_assets\` |
| `--comments` | include Word comments as `[^cN]` notes |
| `--keep-typography` | keep smart quotes, `–`/`—`, `…` (default: ASCII; letters of any language are never touched; NBSP and zero-width chars are always normalised) |
| `--no-heuristic-headings` | don't infer headings from size/bold/numbering in documents without heading styles |
| `--doc-engine auto\|word\|antiword` | `.doc` engine (auto = Word, then antiword) |
| `--force` | ignore the cache |
| `--json` | machine-readable result |

## How it keeps tokens low
1. **Claude is only the dispatcher.** SKILL.md is ~0.75k tokens and the script prints ~0.1k tokens per file, independent of document size. An LLM-in-the-loop conversion costs roughly *read the text + write the Markdown* ≈ 2× the `.md` size.
2. **Deterministic converter** (`.docx` OOXML parsed with the Python stdlib): headings, lists (with real numbering), tables, links, footnotes, bold/italic, code (monospace paragraphs → fenced blocks), equations (OMML → linear text).
3. **Lean output** (cheaper on every later read): same-format runs merged, empty paragraphs/bookmarks/hidden text/TOC/headers/footers dropped, tracked changes accepted, pipe tables without padding (header bold stripped, empty rows/columns dropped), minimal escaping, ASCII typography, images as one-line placeholders.
4. **Heuristics instead of an LLM** for documents without heading styles (large/bold/numbered short lines) and for PDF-converted layouts (tiny positioned text boxes are rebuilt into lines). Always reported in the summary.
5. **Lint by exception**: only problems are reported (merged/flattened tables, equations, dropped comments, scanned-looking docs).
6. **Cache** (`target-docs\.doc2md-manifest.json`, source path + SHA-1 + options): unchanged files cost nothing on re-run. **Batch**: one call, one Word instance for all `.doc` files.
7. **`--outline`** lets a later question read one section (`Read` with offset/limit) instead of the whole file.

Measured on real documents (tokens estimated as `ASCII chars/4 + other chars/2`):

| Document | raw `document.xml` | converted `.md` | `.docx` size |
|---|---|---|---|
| Benchmark Approach (tables, 1 image) | 10.0k | 1.0k | 120 KB |
| HCSS SDLC assessment (23 headings, 7 tables) | 17.7k | 6.4k | 47 KB |
| Architect CV (171 list items) | 44.1k | 7.0k | 20 KB |
| CV-2025 (PDF-converted text boxes) | 42.8k | 2.3k | 73 KB |
| IJECE paper (equations, wide tables, 19 images) | 83.8k | 7.6k | 360 KB |
| Online Services SLA (262 tables, 192 headings) | 849k | 85.2k | 356 KB (converts in < 1 s) |

## `.doc` handling
Type is detected from the file **content**, not the extension (`.doc` files that are really RTF or MHTML, or a `.docx` that is empty/not a zip, are handled or reported). Legacy files go through Word (`scripts/doc2docx.ps1`: hidden, read-only, macros disabled, protected/corrupt files fail fast, the Word process is always closed) and then the same converter. If Word is unavailable or fails and the file is a true binary `.doc`, `antiword` (text only) is used and the result is marked `DEGRADED`.

## Limits
- Layout-driven documents (invoices, forms built from many floating text boxes across drawings) lose their reading order; PDF-converted drawings with many small boxes are rebuilt, others are not.
- Merged cells become empty cells; nested tables are flattened into the cell. First table row is treated as the header.
- Headers/footers, comments (unless `--comments`), images' pixels (no OCR) and charts/SmartArt are not converted. Equations become linear text (`$(a+b)/c$`).
- Numbering labels (`1.2`, `A.`) of headings are rebuilt from Word's numbering definitions; unusual custom formats may differ.
- `.doc` via Word needs Windows with Word installed. `.docx` needs only Python 3.8+.

## Layout
```
doc-2md/
├─ skill/
│  ├─ SKILL.md              source of the skill (the copy you install lives in your Claude skills)
│  └─ scripts/
│     ├─ doc2md.py          converter + CLI (stdlib only)
│     └─ doc2docx.ps1       Word COM batch converter .doc → .docx
├─ tests/test_doc2md.py     unit tests (fixtures built in code)
└─ target-docs/             generated Markdown (+ .doc2md-manifest.json cache)
```

## Install / update
Source only, like meet-scribe: copy the whole `skill/` folder (SKILL.md **and** `scripts/`) into your Claude skills location under the name `doc-2md` (e.g. `<project>\.claude\skills\doc-2md\` or `~\.claude\skills\doc-2md\`). After editing the source, copy it again. The default output path is the `DEFAULT_OUT_WIN` constant in `doc2md.py` (change it or use `-o` / `DOC2MD_OUT` for another location).

## Tests
```
python -X utf8 -I -m unittest discover -s doc-2md/tests -v
```
