# DocxTemplatePopulator

Fills the plain-text content controls in a Word template from a JSON file, saves the populated .docx, and writes a PDF of it. The PDF is produced by code in this repository; no LibreOffice, Word or PDF library is needed.

## Projects

| Project | Kind | What it does |
|---|---|---|
| `WordTemplatePopulator/` | Class library | `TemplatePopulator.Populate(template, json, output)` fills a copy of the template from JSON and returns a `PopulateResult` (counts, unmatched fields, unused values, warnings). Uses `DocumentFormat.OpenXml`. |
| `DocxToPdf/` | Class library | `PdfConverter.Convert(docx, pdf)` renders any .docx to PDF. Uses only the .NET base class library. |
| `WordToPdf/` | Console app | Command-line front end for both libraries. |

## Usage

    dotnet run --project WordToPdf -- docx <template.docx> <data.json> <output.docx>               # populate only
    dotnet run --project WordToPdf -- pdf  <input.docx> <output.pdf>                               # render only
    dotnet run --project WordToPdf -- all  <template.docx> <data.json> <output.docx> <output.pdf>  # both

The original form with four paths and no command, `<template.docx> <data.json> <output.docx> <output.pdf>`, does the same as `all`. Exit code is 1 for bad arguments and 2 for any other error.

## Requirements

- .NET 11 SDK, or change `TargetFramework` in `Directory.Build.props`
- NuGet: only `DocumentFormat.OpenXml` (Open XML SDK), used by `WordTemplatePopulator` to fill the content controls. `DocxToPdf` uses nothing beyond the .NET base class library.

## How fields are matched

Each content control is matched to a JSON key by its **Tag**, then by its **Title**. Matching is case-insensitive. Nested JSON is flattened: `customer.name`, `items[0].sku`. Numbers and booleans become text; null becomes empty; line breaks in values are kept.

Values are always inserted as literal text: XML, field codes, PDF operators and the like appear exactly as typed and are never interpreted. Control characters (other than tab and line breaks) and Unicode bidi override characters are removed, unpaired surrogates become U+FFFD, and a JSON file with duplicate keys is rejected. JSON keys printed to the console have control characters shown as `\uXXXX`.

### Arrays (repeating sections)

To repeat content for each item of a JSON array, put a **Repeating Section** content control in the template (Developer tab) and give it the array's name as its Tag or Title, e.g. `SectionItems`. Inside it, add content controls tagged with the item's property names, e.g. `SectionHeading` and `SectionDetail`.

    { "SectionItems": [ { "SectionHeading": "Heading 1", "SectionDetail": "Detail 1" }, ... ] }

- The first repeating item is copied once per array element, and its controls are filled from that element's properties.
- An empty array removes the section. A missing key leaves the section unchanged and prints a warning.
- Repeating sections can be nested; an inner section is matched against an array inside the current item.

## How the PDF is made

The populated .docx is read directly (ZIP + XML) and written as a PDF 1.7 file following ISO 32000-1:

| Area | Implementation |
|---|---|
| File structure | Header, indirect objects, classic xref table, trailer with /ID, `startxref`, `%%EOF` (`DocxToPdf/PdfWriter.cs`) |
| Streams | Page content and images compressed with FlateDecode |
| Fonts | The 14 standard Type 1 fonts with WinAnsiEncoding and Adobe core AFM widths (`DocxToPdf/PdfFonts.cs`). Nothing is embedded |
| Text | Word fonts are mapped to Helvetica (sans), Times (serif) or Courier (monospace) |
| Images | JPEG passed through (DCTDecode); PNG decoded, with alpha as an /SMask |
| Layout | Styles with inheritance, numbering and bullets, paragraph spacing/indents/alignment/justify, tab stops with leaders, tables (column widths, merged cells, shading, borders, repeating header rows), headers and footers, PAGE / NUMPAGES fields, page and section breaks, page size and margins |

## Limitations

- Fonts are the standard 14, so the PDF will not match Word's font shapes exactly and text outside Windows-1252 (Greek, Cyrillic, CJK, etc.) becomes `?`. Embedding TrueType fonts is the next step if you need that.
- Floating pictures and text boxes are placed inline or skipped; shapes, charts, footnotes and table-style conditional formatting (banded rows) are not drawn.
- Interlaced PNGs are skipped. Right-to-left text is not shaped.
- A table row is never split across pages.
- Output will not be pixel-identical to Word's own PDF export.
