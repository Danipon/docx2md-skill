# docx2md — Claude Code Skill

A Claude Code skill that converts Microsoft Word (`.docx`) files to Markdown using a bundled, zero-dependency Python converter.

## Features

- **Headings, bold, italic, strikethrough** — mapped from Word styles and inline formatting
- **Tables** — including merged cells and SDT content controls
- **Images** — extracted at the correct display size (from DOCX EMU extents), output as `<img width="…">` tags
- **Lists** — bullet and numbered, multi-level
- **Math formulas** — OMML (`<m:oMath>`) rendered as readable text with `(num) / (den)` fractions
- **Drawing canvas diagrams** — WPC floating shapes rendered as `> **[Diagram]** label1 → label2` placeholders
- **SmartArt / Chart fallback images** — extracted when Word embeds a PNG fallback
- **Hyperlinks**, page breaks as `---`

## Installation

Copy the skill into your Claude Code skills directory:

```
~/.claude/skills/docx2md/
├── SKILL.md
└── scripts/
    └── docx2md.py
```

Requires `python-docx`:

```bash
pip install python-docx
```

## Usage

### Direct invocation

```
/docx2md path/to/document.docx
```

The `.md` file is written next to the `.docx` by default (same folder, same stem).

### From another skill

```bash
python ~/.claude/skills/docx2md/scripts/docx2md.py input.docx output.md
```

### Options

| Flag | Effect |
|---|---|
| `--no-images` | Skip all images |
| `--embed-images` | Embed images as base64 data URIs (single-file output) |
| `--images-dir DIR` | Save images to a specific directory |

## Standalone use

`scripts/docx2md.py` works as a standalone CLI with no dependency on Claude Code:

```bash
python docx2md.py report.docx report.md
python docx2md.py report.docx report.md --no-images
python docx2md.py report.docx report.md --embed-images
```
