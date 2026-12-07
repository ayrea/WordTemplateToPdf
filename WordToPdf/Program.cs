using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace WordToPdf;

internal static class Program
{
    private static int Main(string[] args)
    {
        if (args.Length < 4)
        {
            Console.Error.WriteLine(
                "Usage: WordToPdf <template.docx> <data.json> <output.docx> <output.pdf>");
            return 1;
        }

        string templatePath = args[0];
        string jsonPath = args[1];
        string outDocx = args[2];
        string outPdf = args[3];

        try
        {
            if (!File.Exists(templatePath)) throw new FileNotFoundException("Template not found", templatePath);
            if (!File.Exists(jsonPath)) throw new FileNotFoundException("JSON data file not found", jsonPath);

            var data = LoadJson(jsonPath);
            Console.WriteLine($"Loaded {data.Count} value(s) from {jsonPath}");

            PopulateDocument(templatePath, outDocx, data);
            Console.WriteLine($"Populated Word document written to {outDocx}");

            Pdf.DocxToPdf.Convert(outDocx, outPdf);
            Console.WriteLine($"PDF written to {outPdf}");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"ERROR: {ex.Message}");
            return 2;
        }
    }

    // ---------------------------------------------------------------- JSON

    /// <summary>
    /// Flattens JSON into a case-insensitive dictionary. Nested objects use dotted
    /// paths ("customer.name") and arrays use indexes ("items[0].name").
    /// </summary>
    private static Dictionary<string, string> LoadJson(string path)
    {
        using var stream = File.OpenRead(path);
        using var doc = JsonDocument.Parse(stream, new JsonDocumentOptions
        {
            AllowTrailingCommas = true,
            CommentHandling = JsonCommentHandling.Skip
        });

        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        Flatten(doc.RootElement, "", result);
        return result;
    }

    private static void Flatten(JsonElement el, string prefix, Dictionary<string, string> result)
    {
        switch (el.ValueKind)
        {
            case JsonValueKind.Object:
                foreach (var p in el.EnumerateObject())
                    Flatten(p.Value, prefix.Length == 0 ? p.Name : $"{prefix}.{p.Name}", result);
                break;
            case JsonValueKind.Array:
                int i = 0;
                foreach (var item in el.EnumerateArray())
                    Flatten(item, $"{prefix}[{i++}]", result);
                break;
            case JsonValueKind.String:
                result[prefix] = el.GetString() ?? "";
                break;
            case JsonValueKind.Number:
                result[prefix] = el.GetRawText(); // keeps number exactly as written
                break;
            case JsonValueKind.True:
                result[prefix] = "True";
                break;
            case JsonValueKind.False:
                result[prefix] = "False";
                break;
            case JsonValueKind.Null:
                result[prefix] = "";
                break;
        }
    }

    // ---------------------------------------------------------------- Word

    private static void PopulateDocument(string templatePath, string outputPath, Dictionary<string, string> data)
    {
        string? dir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        // Never modify the template: work on a copy.
        File.Copy(templatePath, outputPath, overwrite: true);

        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var unmatched = new List<string>();
        int replaced = 0;

        using (var wordDoc = WordprocessingDocument.Open(outputPath, true))
        {
            var main = wordDoc.MainDocumentPart
                       ?? throw new InvalidOperationException("The file has no main document part.");

            if (main.Document is not null)
                replaced += ReplaceControls(main.Document, data, used, unmatched);

            foreach (var h in main.HeaderParts)
                if (h.Header is not null) replaced += ReplaceControls(h.Header, data, used, unmatched);

            foreach (var f in main.FooterParts)
                if (f.Footer is not null) replaced += ReplaceControls(f.Footer, data, used, unmatched);

            if (main.FootnotesPart?.Footnotes is { } fn) replaced += ReplaceControls(fn, data, used, unmatched);
            if (main.EndnotesPart?.Endnotes is { } en) replaced += ReplaceControls(en, data, used, unmatched);

            main.Document?.Save();
            foreach (var h in main.HeaderParts) h.Header?.Save();
            foreach (var f in main.FooterParts) f.Footer?.Save();
        }

        Console.WriteLine($"Replaced {replaced} content control(s).");

        foreach (var name in unmatched.Distinct(StringComparer.OrdinalIgnoreCase))
            Console.WriteLine($"  WARNING: no JSON value for field '{name}' (left unchanged)");

        foreach (var key in data.Keys.Where(k => !used.Contains(k)))
            Console.WriteLine($"  NOTE: JSON value '{key}' was not used by any field");
    }

    private static int ReplaceControls(OpenXmlElement root, Dictionary<string, string> data,
        HashSet<string> used, List<string> unmatched)
    {
        int count = 0;

        // Reverse document order so nested controls are handled before their parents.
        var controls = root.Descendants<SdtElement>().Reverse().ToList();

        foreach (var sdt in controls)
        {
            if (sdt.Parent is null) continue; // already removed with an outer control

            var props = sdt.SdtProperties;
            if (props is null) continue;

            // Leave checkboxes (w14:checkbox) and similar non-text controls alone.
            if (props.Descendants().Any(e => e.LocalName == "checkbox")) continue;

            string? tag = props.GetFirstChild<Tag>()?.Val?.Value;
            string? alias = props.GetFirstChild<SdtAlias>()?.Val?.Value;

            string? key = FirstMatch(data, tag, alias);
            if (key is null)
            {
                string? label = tag ?? alias;
                if (!string.IsNullOrEmpty(label)) unmatched.Add(label);
                continue;
            }

            if (SetControlText(sdt, data[key]))
            {
                used.Add(key);
                count++;
            }
        }

        return count;
    }

    private static string? FirstMatch(Dictionary<string, string> data, params string?[] names)
    {
        foreach (var n in names)
            if (!string.IsNullOrWhiteSpace(n) && data.ContainsKey(n))
                return n;
        return null;
    }

    /// <summary>Replaces the content of a plain-text content control with the given value.</summary>
    private static bool SetControlText(SdtElement sdt, string value)
    {
        OpenXmlElement? content = sdt.ChildElements.FirstOrDefault(e =>
            e is SdtContentRun or SdtContentBlock or SdtContentCell or SdtContentRow);
        if (content is null) return false;

        // Block-level control with no paragraph yet (empty control).
        if (content is SdtContentBlock && !content.Descendants<Paragraph>().Any())
            content.AppendChild(new Paragraph());

        // Keep only the first paragraph of a multi-paragraph control.
        var paragraphs = content.Descendants<Paragraph>().ToList();
        foreach (var extra in paragraphs.Skip(1))
            extra.Remove();

        var runs = content.Descendants<Run>().ToList();
        Run target;

        if (runs.Count == 0)
        {
            target = new Run();
            if (content is SdtContentRun)
                content.AppendChild(target);
            else
            {
                var p = content.Descendants<Paragraph>().FirstOrDefault();
                if (p is null) return false;
                p.AppendChild(target);
            }
        }
        else
        {
            target = runs[0];
            foreach (var extra in runs.Skip(1))
                extra.Remove();

            // Keep formatting (RunProperties); drop old text/breaks/etc.
            foreach (var child in target.ChildElements.Where(c => c is not RunProperties).ToList())
                child.Remove();
        }

        // Remove "placeholder" look and flag.
        sdt.SdtProperties?.RemoveAllChildren<ShowingPlaceholder>();
        var rPr = target.RunProperties;
        if (rPr?.RunStyle?.Val?.Value == "PlaceholderText")
            rPr.RunStyle.Remove();

        var lines = value.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        for (int i = 0; i < lines.Length; i++)
        {
            if (i > 0) target.AppendChild(new Break());
            target.AppendChild(new Text(lines[i]) { Space = SpaceProcessingModeValues.Preserve });
        }

        return true;
    }
}
