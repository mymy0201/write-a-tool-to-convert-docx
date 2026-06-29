# PDF to DOCX Word Converter

This bundle converts `.pdf` files to `.docx` using Microsoft Word's built-in PDF import engine. This is the best available local path on this machine for preserving the original layout while producing an editable DOCX.

Word is visible by default during conversion. This is intentional: Word may show a one-time PDF import warning or first-run prompt, and hiding Word can make that prompt block the conversion in the background.

## Files

- `pdf_to_docx_word.bat` - double-clickable Windows launcher
- `pdf_to_docx_word.ps1` - PowerShell conversion script

## One-Click Folder Conversion

Put one or more `.pdf` files in the same folder as `pdf_to_docx_word.bat`, then double-click the batch file.

The tool creates a folder named `Converted` beside the batch file and writes one `.docx` for each `.pdf`.

Example:

```text
pdf_to_docx_word.bat
pdf_to_docx_word.ps1
sample.pdf
Converted\sample.docx
```

## Command-Line Usage

Convert PDFs in the same folder as the tool:

```powershell
.\pdf_to_docx_word.bat
```

Convert one PDF:

```powershell
.\pdf_to_docx_word.bat -InputPath "C:\path\file.pdf"
```

Convert all PDFs in a folder:

```powershell
.\pdf_to_docx_word.bat -InputPath "C:\path\pdf-folder"
```

Choose a different output folder:

```powershell
.\pdf_to_docx_word.bat -InputPath "C:\path\file.pdf" -OutputDir "C:\path\Converted"
```

Convert PDFs in subfolders too:

```powershell
.\pdf_to_docx_word.bat -InputPath "C:\path\pdf-folder" -Recurse
```

Run Word hidden after you have already cleared any first-run or PDF-import prompts:

```powershell
.\pdf_to_docx_word.bat -InputPath "C:\path\file.pdf" -HiddenWord
```

## Format-Preservation Notes

- This uses Microsoft Word's PDF import, so text is usually editable.
- Layout preservation depends on the PDF. Scanned PDFs may become image-only pages inside Word.
- If exact visual fidelity is more important than editability, export the PDF pages as images and insert them into a DOCX instead; that preserves appearance but the text will not be editable.
- Microsoft Word must be installed on the machine.
