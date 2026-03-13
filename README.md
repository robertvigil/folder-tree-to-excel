# FolderTreeToExcel

Replicates Windows `tree /f` output in an Excel worksheet with clickable hyperlinks. Runs as a VBA macro inside Excel.

## What It Does

Prompts for a folder, then recursively walks its contents and writes a tree-style listing to the active sheet:

- **Tree structure** — Unicode box-drawing characters rendered in Consolas for clean alignment
- **Subfolders first** — folders listed before files at each level, displayed in bold
- **Clickable files** — every file name is a hyperlink that opens the file directly from Excel
- **Archive status** — column B shows a green checkmark for files whose archive bit is clear (already backed up)
- **File comments** — column C shows each file's Comments property (from Properties > Details). Disabled by default (`ENABLE_COMMENTS = False`) due to slow `Shell.Application` lookups on large trees
- **Full depth** — recursively processes all nested subfolders

## Usage

1. Open a new or existing workbook (save as `.xlsm` if needed)
2. Open the VBA editor (`Alt+F11`), insert a new module, and paste `folder-tree-to-excel.bas`
3. Run `FolderTreeToExcel` from the macro menu (`Alt+F8`)
4. Pick a folder in the dialog that appears
5. The tree is written to the active sheet starting at A1

## Features

- **Unicode box-drawing** — uses `U+2500`, `U+2502`, `U+251C`, `U+2514` for proper tree lines
- **Monospaced output** — Consolas font at 10pt for alignment
- **Hyperlinked files** — click any file name to open it; hyperlink styling overridden to match tree font
- **Auto-fit columns** — columns A-C auto-size to fit content
- **No external dependencies** — uses `Scripting.FileSystemObject` and `Shell.Application` (standard Windows scripting)

## Configuration

At the top of `FolderTreeToExcel`:

```vba
Const ENABLE_COMMENTS As Boolean = False  ' set True to populate column C
```

File comments use `Shell.Application` / `GetDetailsOf()` which is noticeably slower than the rest of the macro on large directory trees. Enable only when you need the data.

## Requirements

- Microsoft Excel with VBA support (desktop)
- Windows (uses `Scripting.FileSystemObject`)

## Built With

Vibe-coded with [Claude Code](https://claude.ai/claude-code) (Anthropic)
