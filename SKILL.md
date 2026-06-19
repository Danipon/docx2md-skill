---
name: docx2md
description: Convert a DOCX (Word) file to Markdown using the local docx2md.py converter. Use this skill whenever the user wants to convert a .docx file to Markdown, says "convert this Word document", "turn this docx into md", or needs a DOCX read as Markdown. Also invoke it as a sub-step inside other skills that need to extract content from a .docx file before processing it (e.g. cost estimator reading a spec doc, marketing skill reading a technical doc). The converter is fully offline and handles headings, tables, lists, images (with correct sizing), math formulas, SDT content controls, and drawing canvas diagrams.
---

# docx2md

Convert a DOCX file to Markdown using the local converter script.

## Converter

The script is bundled inside this skill at `scripts/docx2md.py`, installed under the user's Claude skills directory.

Run it as:
```
python ~/.claude/skills/docx2md/scripts/docx2md.py <input.docx> <output.md>
```

`~` expands to the home directory on all platforms (bash, zsh, PowerShell). Requires `python-docx` (already installed on this machine).

## Steps

1. **Resolve the input path.**
   - If the argument is a relative path, resolve it against the current working directory.
   - If it looks like just a filename, check the current directory first, then ask the user if not found.

2. **Determine the output path** (unless the caller specifies one):
   - Same directory as the input, same stem, `.md` extension.
   - Example: `samples/report.docx` → `samples/report.md`

3. **Run the converter:**
   ```
   python ~/.claude/skills/docx2md/scripts/docx2md.py "<input>" "<output>"
   ```

4. **Report the result.** Always print the absolute path to the `.md` file. If images were extracted, mention the images folder too. This lets calling skills know exactly where to find the output.

5. **Handle errors:**
   | Situation | Action |
   |---|---|
   | Input file not found | Tell the user; ask them to verify the path |
   | Conversion error | Show stderr from the script |
   | `python-docx` missing | Run `pip install python-docx` |

## Options

Pass extra flags to the converter if needed:

| Flag | Effect |
|---|---|
| `--no-images` | Skip all images (faster, plain-text output) |
| `--embed-images` | Embed images as base64 data URIs (single-file output) |
| `--images-dir DIR` | Save images to a specific directory instead of `<stem>_images/` |

## What the converter supports

- Headings (mapped from Word styles), bold, italic, strikethrough
- Tables, including merged cells and SDT content controls
- Bullet and numbered lists
- Inline and block images — sized correctly from the DOCX EMU extents
- OMML math formulas → readable text, fractions as `(num) / (den)`
- WPC drawing canvas diagrams → `> **[Diagram]** label1 → label2` placeholders
- SmartArt / Chart fallback images (when Word embeds a PNG fallback)
- Hyperlinks
- Page breaks as `---`

## When called from another skill

Run the converter command directly without narrating it. Only surface output to the user if the conversion fails or produces unexpected warnings. Return the output `.md` path so the calling skill can read it.
