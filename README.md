# <img src="docfmt/assets/app64.png" width="40"> DocFormatter
Turns TXT/Markdown into formatted DOCX, PPTX and PDF, using a template or a plain-language format description.

## Run on Kubuntu
    sudo apt install python3-venv python3-tk libreoffice
    ./run.sh                 # GUI
    ./run.sh samples/content.md -o out.docx --spec samples/docx_format.txt --pdf
    ./run.sh samples/content.md -o out.pptx --spec samples/pptx_format.txt --pdf

Save a format: add `--save-profile NAME`, reuse with `--profile NAME` (or the GUI buttons). Profiles live in `~/.docfmt/`.

## Template attributes
    ./run.sh template.docx --analyze -o report.json
Reports styles (headings, paragraph, character, table), sections, tables, theme, and fields: Word fields, content controls and `{{name}}`, `«name»`, `<<name>>`, `[[name]]` placeholders. PPTX reports layouts, placeholders, tables, sections and fields. In the GUI, "Load template" opens the same report.

## Library, themes and menu entry
Save a loaded template as a full template or as a format profile, then reuse it from **Library**. Choose System, Light or Dark in the header. `./install-desktop.sh` adds the app and icon to your menu.

## Fill a template (keeps everything else)
Load a template, click **Fill template**, type values and save. Or:

    ./run.sh info.txt --template form.docx --fill -o filled.docx

`info.txt` has `Name: value` lines (matching placeholders, content controls, table labels or `Label:` lines), then optional `# Heading` blocks that replace the plain text under that heading.

## Edit areas
**Edit areas** lists table cells under their top row, marks (per question and total), headers, footers and text. Change any value and **Save as**; only edited characters are replaced.

## Content markers
`#` headings, `-` bullets, `|` tables, triple-backtick code, `Note:` speaker notes, `+ ` added context.

## Online version
https://iqbalsound.github.io/docformatter/ (runs in the browser; no PDF export or template library).

## Publish and release
    git remote add origin git@github.com:iqbalsound/docformatter.git
    git push -u origin main
    git tag v1.6.0 && git push origin v1.6.0

## Limits
- Templates: DOCX keeps styles, page setup, header and footer; PPTX keeps theme and layouts. Long slide text is not auto-fitted in template mode.
- The format description is matched by patterns (fonts, sizes, margins, colours), not free-form AI.
- PDF needs LibreOffice. Install the Aptos fonts, or PDFs use substitutes.

## License
Copyright (c) 2026 Iqbal Uddin Khan. All rights reserved. See [LICENSE](LICENSE).
