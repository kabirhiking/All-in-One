# All-in-One: DOCX to Excel Extractor

A tiny Python tool to parse a Word (`.docx`) file and export three Excel files: chapters, sections, and hadiths.

## Prerequisites
- Python 3.11+
- Windows PowerShell

## Install
In the workspace root:

```powershell
$ws = "c:\Users\Pc\Desktop\Skill Test\All in One"
Push-Location $ws
$py = "C:/Users/Pc/AppData/Local/Programs/Python/Python311/python.exe"
& $py -m pip install -r requirements.txt
Pop-Location
```

## Run
Generates `chapters_out.xlsx`, `sections_out.xlsx`, and `hadiths_out.xlsx` (falls back to `*_alt.xlsx` if files are open):

```powershell
$ws = "c:\Users\Pc\Desktop\Skill Test\All in One"
Push-Location $ws
$py = "C:/Users/Pc/AppData/Local/Programs/Python/Python311/python.exe"
& $py scripts/extract_to_excel.py
Pop-Location
```

## How it works
- Reads `All in One.docx`.
- Uses bold paragraphs as headings:
  - Bold with chapter markers → chapter
  - Other bold → section
- Groups hadiths by numbering at the start (e.g., `[1]`, `(২)`, `3.`, `৪)`).
- Writes each hadith as a single cell, removes blank rows.

## Output schema
- chapters_out.xlsx: `id`, `chapter`
- sections_out.xlsx: `id`, `section`
- hadiths_out.xlsx (or `_alt`): `id`, `hadith`

## Customize
- Update detection rules in `scripts/extract_to_excel.py`:
  - `is_hadith_number_start()` for numbering styles.
  - Heading keywords in chapter detection.

## Notes
- Close any open Excel files before running to avoid `_alt.xlsx` fallback.
