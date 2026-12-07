using System.Xml.Linq;

namespace WordToPdf.Pdf;

/// <summary>
/// Converts a .docx file to a PDF 1.7 (ISO 32000-1) file without any external libraries or programs.
/// The Word document is read with System.IO.Compression and System.Xml.Linq, laid out into pages, and
/// written with <see cref="PdfWriter"/> using the 14 standard PDF fonts.
/// </summary>
internal static class DocxToPdf
{
    public static void Convert(string docxPath, string pdfPath)
    {
        using var pkg = new DocxPackage(docxPath);

        var mainDoc = pkg.LoadXml(pkg.MainPartPath)
                      ?? throw new InvalidOperationException("The .docx file has no main document part.");
        var body = mainDoc.Root?.Child("body")
                   ?? throw new InvalidOperationException("The .docx main part has no w:body element.");

        var ctx = new DocContext(pkg);
        var mainRels = pkg.LoadRels(pkg.MainPartPath);
        var env = new LayoutEnv(ctx, mainRels);
        var flow = new PageFlow(ctx, mainRels);

        // ---- Split the body into sections and lay each one out onto pages.
        var setup = new PageSetup();
        var pending = new List<XElement>();

        void FlushSection(XElement? sectPr)
        {
            setup = PageSetup.Parse(sectPr, setup);
            var items = Layouter.BuildBlocks(env, pending, setup.BodyWidth);
            pending.Clear();
            flow.AddSection(setup, items);
        }

        foreach (var e in body.Elements())
        {
            if (e.Name == W.w + "sectPr") continue;
            pending.Add(e);

            var sp = e.Name == W.w + "p" ? e.Child("pPr").Child("sectPr") : null;
            if (sp != null) FlushSection(sp);
        }
        if (pending.Count > 0 || flow.Pages.Count == 0) FlushSection(body.Child("sectPr"));
        flow.EnsureOnePage();

        // ---- Render pages (headers and footers need the final page count).
        var pages = flow.Pages;
        int total = pages.Count;
        var contents = new List<byte[]>();

        for (int pi = 0; pi < total; pi++)
        {
            var rec = pages[pi];
            var canvas = new PageCanvas(rec.S.PageW, rec.S.PageH, ctx.Res);

            foreach (var op in rec.Ops) op(canvas);

            double hy = rec.S.HeaderDist;
            foreach (var it in flow.BuildPart(flow.HeaderRef(rec.S, rec.IsFirst), rec.S, pi + 1, total))
            {
                it.DrawAll(canvas, rec.S.ML, hy);
                hy += it.Height;
            }

            var footer = flow.BuildPart(flow.FooterRef(rec.S, rec.IsFirst), rec.S, pi + 1, total);
            double fy = rec.S.PageH - rec.S.FooterDist - footer.Sum(i => i.Height);
            foreach (var it in footer)
            {
                it.DrawAll(canvas, rec.S.ML, fy);
                fy += it.Height;
            }

            contents.Add(canvas.ToBytes());
        }

        // ---- Assemble the PDF file structure (ISO 32000-1, chapter 7.7).
        var w = new PdfWriter();
        int catalogId = w.Reserve();
        int pagesId = w.Reserve();
        int infoId = w.Reserve();

        var pageIds = new List<int>();
        for (int pi = 0; pi < total; pi++)
        {
            int contentId = w.AddStream("", contents[pi]);
            var s = pages[pi].S;
            int pageId = w.Add(
                $"<< /Type /Page /Parent {pagesId} 0 R /MediaBox [0 0 {PdfWriter.N(s.PageW)} {PdfWriter.N(s.PageH)}] /Contents {contentId} 0 R >>");
            pageIds.Add(pageId);
        }

        var fontEntries = new List<string>();
        foreach (var kv in ctx.Res.Fonts)
        {
            int fid = w.Add($"<< /Type /Font /Subtype /Type1 /BaseFont /{kv.Key} /Encoding /WinAnsiEncoding >>");
            fontEntries.Add($"/{kv.Value} {fid} 0 R");
        }

        var imageEntries = new List<string>();
        foreach (var kv in ctx.Res.Images)
        {
            var img = kv.Key;
            string common = $"/Type /XObject /Subtype /Image /Width {img.Width} /Height {img.Height} /BitsPerComponent {img.BitsPerComponent}";

            int iid;
            if (img.IsJpeg)
            {
                string decode = img.Decode != null ? $" /Decode {img.Decode}" : "";
                iid = w.AddStream($"{common} /ColorSpace {img.ColorSpace} /Filter /DCTDecode{decode}", img.Data, compress: false);
            }
            else
            {
                string smask = "";
                if (img.Alpha != null)
                {
                    int mid = w.AddStream(
                        $"/Type /XObject /Subtype /Image /Width {img.Width} /Height {img.Height} /ColorSpace /DeviceGray /BitsPerComponent 8",
                        img.Alpha);
                    smask = $" /SMask {mid} 0 R";
                }
                iid = w.AddStream($"{common} /ColorSpace {img.ColorSpace}{smask}", img.Data);
            }
            imageEntries.Add($"/{kv.Value} {iid} 0 R");
        }

        string resources = "<< /ProcSet [/PDF /Text /ImageB /ImageC]";
        if (fontEntries.Count > 0) resources += $" /Font << {string.Join(" ", fontEntries)} >>";
        if (imageEntries.Count > 0) resources += $" /XObject << {string.Join(" ", imageEntries)} >>";
        resources += " >>";

        string kids = string.Join(" ", pageIds.Select(i => $"{i} 0 R"));
        w.Set(pagesId, $"<< /Type /Pages /Kids [{kids}] /Count {pageIds.Count} /Resources {resources} >>");
        w.Set(catalogId, $"<< /Type /Catalog /Pages {pagesId} 0 R /Lang (en-US) >>");

        string title = Path.GetFileNameWithoutExtension(docxPath);
        w.Set(infoId,
            $"<< /Title {PdfWriter.TextString(title)} /Producer (WordToPdf) /CreationDate {PdfWriter.DateString(DateTimeOffset.UtcNow)} >>");

        string? dir = Path.GetDirectoryName(Path.GetFullPath(pdfPath));
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        using var fs = File.Create(pdfPath);
        w.Save(fs, catalogId, infoId);
    }
}
