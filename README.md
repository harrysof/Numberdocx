# Simple Word Page Stamper

A Windows desktop tool that adds precise page numbers (or any custom text) to `.docx` files using real Word page layout via COM automation.

## Why this exists

Word's built-in page numbering lives in headers/footers and can be tricky to control when you need numbers on specific pages only, want to skip certain pages, or need a custom format like Roman numerals. This tool stamps numbers as floating text boxes anchored to exact rendered pages — bypassing all of that.

## Requirements

- **Windows only** (uses COM automation to drive Microsoft Word)
- **Microsoft Word** must be installed
- **Python 3.8+**
- **pywin32** — the tool will offer to install it automatically on first run

## Running

```bash
python page_numbering_tool.py
```

No installation needed. If `pywin32` is missing, a prompt will appear to install it.

## Features

### Range numbering
Stamp incrementing numbers across a page range:
- Set **From page** / **To page** and the starting number
- **Number formats:** decimal (`1, 2, 3`), Roman upper (`I, II, III`), Roman lower (`i, ii, iii`), letters upper (`A, B, C`), letters lower (`a, b, c`)
- **Prefix / Suffix** — e.g. prefix `Page ` + suffix `` → `Page 1`, or prefix `` + suffix `/12` → `1/12`
- **Hide pages** — list pages to skip (e.g. `3, 5-6`); they still count toward numbering but receive no stamp

### Single-page stamp
Place any arbitrary text on one specific page — useful for cover pages, annexes, or one-off labels.

### Shared style settings
Both modes share:

| Setting | Options |
|---|---|
| Position | Top / Bottom |
| Alignment | Left / Center / Right |
| Font | Times New Roman, Arial, Calibri, Georgia, Garamond, Cambria, Courier New |
| Font size | 6–72 pt (0.5 pt steps) |
| Color | Any hex color (e.g. `000000` for black) |
| Bold / Italic | Checkboxes |
| Vertical offset | Fine-tune distance from the page edge |
| Box width / height | Size of the text box in points |

### Remove stamps
The **Remove tool stamps** button clears all stamps previously placed by this tool, identified by a hidden marker in each shape's alt-text. It will not touch any other content.

### Backup
The **Create backup before saving** checkbox (on by default) copies the original file to `filename_stamper_backup.docx` before any changes are written. If a backup already exists, a timestamp is appended.

## How it works

Word does not store fixed page positions in the `.docx` XML — pages are calculated at render time. This tool opens the document invisibly through the Word COM API, calls `Repaginate()` to force layout, then uses `GoTo(Page)` to get an anchor at the correct page and places a borderless, transparent text box at the computed position. Each stamp is tagged with the tool's marker (`SimplePageStamper`) and its page number so it can be selectively replaced or removed later.

## Notes

- The document is saved in-place (over the original). Use the backup option if this matters.
- Stamps are floating shapes — they will not appear in the document's paragraph flow and will not affect layout.
- Hidden pages still increment the counter; they just receive no visible stamp.
- Page ranges must fall within the actual page count of the document.
