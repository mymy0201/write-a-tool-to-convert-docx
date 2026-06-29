# Xteink DOCX Converter

`xteink_docx_converter.py` converts a `.docx` file into Xteink-friendly reading files.

Important format note: I could not verify an official Xteink-published binary specification. The `.xtc` and `.xtch` writers are based on the client-side format routines exposed by https://liashkov.site/epub-to-xtc-converter/: XTC is a page-image container using `XTG` pages, and XTCH is a high-quality 2-bit grayscale variant using `XTH` pages.

## Quick Start

```powershell
# Default export: fast .xtc beside the DOCX
python .\xteink_docx_converter.py .\book.docx

# See all output formats
python .\xteink_docx_converter.py --list-formats
```

Windows users can run the included batch wrapper for one-click EPUB conversion. Put one or more `.docx` files in the same folder as `xteink_docx_converter.bat`, then double-click the batch file or run it from PowerShell. It creates a `Converted` folder beside the batch file and writes one `.epub` for each `.docx`.

```powershell
.\xteink_docx_converter.bat
```

Example result:

```text
xteink_docx_converter.bat
xteink_docx_converter.py
book.docx
Converted\book.epub
```

The batch file uses the bundled Codex Python runtime on this machine and falls back to `python` if that runtime is not present.

On this machine, use the bundled Python runtime if system Python is not configured:

```powershell
& 'C:\Users\phamt\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' .\xteink_docx_converter.py .\book.docx
```

## Export One Output At A Time

Each command below creates exactly one deliverable. Use `-o` to choose the output file name. If `-o` is omitted, the file is written beside the input DOCX with the matching extension.

### Fast XTC

Use this for the normal Xteink `.xtc` page-image file. It uses 1-bit black/white pages.

```powershell
python .\xteink_docx_converter.py .\book.docx --export-xtc -o .\book.xtc
```

Equivalent legacy form:

```powershell
python .\xteink_docx_converter.py .\book.docx --format xtc -o .\book.xtc
```

### High-Quality XTCH

Use this when the reader accepts `.xtch`. It uses 2-bit grayscale pages and produces a larger file.

```powershell
python .\xteink_docx_converter.py .\book.docx --export-xtch -o .\book.xtch
```

### Optimized EPUB

Use this as the safest fallback format. Images are converted to grayscale baseline JPEG and capped to the selected device width.

```powershell
python .\xteink_docx_converter.py .\book.docx --export-epub -o .\book.epub --title "Book Title" --language vi
```

### Plain TXT

Use this for a simple text fallback. Image positions appear as `[Image: image001.png]` placeholders.

```powershell
python .\xteink_docx_converter.py .\book.docx --export-txt -o .\book.txt --wrap-width 34 --bom
```

### Sidecar Images

`--extract-images` can be added to any individual export command. It writes the original embedded DOCX image files to a folder.

```powershell
python .\xteink_docx_converter.py .\book.docx --export-epub -o .\book.epub --extract-images .\book-images
```

## Export All Variants

There is no combined "export all" mode. Run the individual commands you need so each output can use its own file name and options:

```powershell
python .\xteink_docx_converter.py .\book.docx --export-xtc  -o .\book.xtc
python .\xteink_docx_converter.py .\book.docx --export-xtch -o .\book.xtch
python .\xteink_docx_converter.py .\book.docx --export-epub -o .\book.epub --title "Book Title" --language vi
python .\xteink_docx_converter.py .\book.docx --export-txt  -o .\book.txt --wrap-width 34 --bom
```

## What It Preserves

- Paragraph text
- Heading markers
- List item markers
- Table rows as pipe-separated text, or simple EPUB tables
- Hyperlinks as visible text followed by the URL
- Tabs and line breaks
- Embedded DOCX images in EPUB output
- Embedded DOCX images rendered into XTC/XTCH page bitmaps
- Image placeholders such as `[Image: image001.png]` in TXT output
- Sidecar image extraction with `--extract-images`

## XTC/XTCH Options

Defaults mirror the reference converter's Xteink X4 preset where practical: `480x800`, `34 px` text, `120%` line height, `16 px` margins, and `70%` Floyd-Steinberg dithering.

```powershell
python .\xteink_docx_converter.py .\book.docx --format xtc --device xteink-x4
python .\xteink_docx_converter.py .\book.docx --format xtch --device xteink-x3
python .\xteink_docx_converter.py .\book.docx --format xtc --device custom --width 480 --height 800
```

## Limits

- The XTC/XTCH output is rendered by this Python tool from extracted DOCX blocks. It matches the reference byte container layout, but pagination will not be identical to the browser/WASM EPUB renderer used by the reference site.
- TXT output is plain text, so it cannot embed binary images. Use `--extract-images` to export sidecar images, or use `--format epub` to embed images in the EPUB package.
- Comments, tracked-change metadata, headers, footers, footnotes, and complex page layout are not preserved.
- DOCX list numbering is flattened to simple bullets because the stock Xteink reader has limited formatting support.
