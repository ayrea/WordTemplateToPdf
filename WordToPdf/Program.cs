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

            var (root, data) = LoadJson(jsonPath);
            Console.WriteLine($"Loaded {data.Count} value(s) from {jsonPath}");

            PopulateDocument(templatePath, outDocx, root, data);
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
    /// Loads the JSON. Returns the raw root (used to expand repeating sections) and a
    /// case-insensitive flattened dictionary. Nested objects use dotted paths
    /// ("customer.name") and arrays use indexes ("items[0].name").
    /// </summary>
    private static (JsonElement Root, Dictionary<string, string> Flat) LoadJson(string path)
    {
        using var stream = File.OpenRead(path);
        using var doc = JsonDocument.Parse(stream, new JsonDocumentOptions
        {
            AllowTrailingCommas = true,
            CommentHandling = JsonCommentHandling.Skip
        });

        var root = doc.RootElement.Clone(); // outlives the JsonDocument
        return (root, FlattenToDictionary(root));
    }

    private static Dictionary<string, string> FlattenToDictionary(JsonElement el)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        Flatten(el, "", result);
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

    private static void PopulateDocument(string templatePath, string outputPath, JsonElement root,
        Dictionary<string, string> data)
    {
        string? dir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        // Never modify the template: work on a copy.
        File.Copy(templatePath, outputPath, overwrite: true);

        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var unmatched = new List<string>();
        var handled = new HashSet<SdtElement>(); // controls already filled inside repeated items
        int replaced = 0, repeated = 0;

        using (var wordDoc = WordprocessingDocument.Open(outputPath, true))
        {
            var main = wordDoc.MainDocumentPart
                       ?? throw new InvalidOperationException("The file has no main document part.");

            var parts = new List<OpenXmlPartRootElement>();
            if (main.Document is not null) parts.Add(main.Document);
            foreach (var h in main.HeaderParts) if (h.Header is not null) parts.Add(h.Header);
            foreach (var f in main.FooterParts) if (f.Footer is not null) parts.Add(f.Footer);
            if (main.FootnotesPart?.Footnotes is { } fn) parts.Add(fn);
            if (main.EndnotesPart?.Endnotes is { } en) parts.Add(en);

            foreach (var part in parts)
            {
                // Arrays first: clone repeating-section items and fill them from each element.
                repeated += ExpandRepeatingSections(part, root, "", data, used, unmatched, handled);
                replaced += ReplaceControls(part, data, used, unmatched, handled);
            }

            foreach (var part in parts) part.Save();
        }

        Console.WriteLine($"Replaced {replaced} content control(s); created {repeated} repeated item(s).");

        foreach (var name in unmatched.Distinct(StringComparer.OrdinalIgnoreCase))
            Console.WriteLine($"  WARNING: no JSON value for field '{name}' (left unchanged)");

        foreach (var key in data.Keys.Where(k => !used.Contains(k)))
            Console.WriteLine($"  NOTE: JSON value '{key}' was not used by any field");
    }

    // ---------------------------------------------------------------- Repeating sections

    private static bool HasProp(SdtElement sdt, string localName) =>
        sdt.SdtProperties?.ChildElements.Any(e => e.LocalName == localName) == true;

    private static bool IsRepeatingSection(SdtElement sdt) => HasProp(sdt, "repeatingSection");
    private static bool IsRepeatingItem(SdtElement sdt) => HasProp(sdt, "repeatingSectionItem");

    private static OpenXmlElement? GetSdtContent(SdtElement sdt) =>
        sdt.ChildElements.FirstOrDefault(e =>
            e is SdtContentRun or SdtContentBlock or SdtContentCell or SdtContentRow);

    private static (string? Tag, string? Alias) GetLabels(SdtElement sdt) =>
        (sdt.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value,
         sdt.SdtProperties?.GetFirstChild<SdtAlias>()?.Val?.Value);

    /// <summary>Case-insensitive property lookup, Tag first then Title (like <see cref="FirstMatch"/>).</summary>
    private static bool TryGetProperty(JsonElement scope, out string name, out JsonElement value,
        params string?[] names)
    {
        if (scope.ValueKind == JsonValueKind.Object)
            foreach (var n in names)
            {
                if (string.IsNullOrWhiteSpace(n)) continue;
                foreach (var p in scope.EnumerateObject())
                    if (string.Equals(p.Name, n, StringComparison.OrdinalIgnoreCase))
                    {
                        name = p.Name;
                        value = p.Value;
                        return true;
                    }
            }
        name = "";
        value = default;
        return false;
    }

    /// <summary>
    /// Expands every repeating-section control in <paramref name="container"/> (outermost first)
    /// whose Tag/Title names an array in <paramref name="scope"/>: the first repeating item is
    /// cloned once per array element and its child controls are filled from that element.
    /// Returns the number of items created.
    /// </summary>
    private static int ExpandRepeatingSections(OpenXmlElement container, JsonElement scope, string pathPrefix,
        Dictionary<string, string> rootData, HashSet<string> used, List<string> unmatched,
        HashSet<SdtElement> handled)
    {
        int created = 0;

        // Outermost repeating sections only; nested ones are expanded per cloned item.
        var sections = container.Descendants<SdtElement>()
            .Where(IsRepeatingSection)
            .Where(s => !s.Ancestors<SdtElement>()
                .TakeWhile(a => !ReferenceEquals(a, container))
                .Any(IsRepeatingSection))
            .ToList();

        foreach (var section in sections)
        {
            handled.Add(section);
            var (tag, alias) = GetLabels(section);

            if (!TryGetProperty(scope, out string name, out JsonElement array, tag, alias)
                || array.ValueKind != JsonValueKind.Array)
            {
                string? label = tag ?? alias;
                if (!string.IsNullOrEmpty(label)) unmatched.Add(pathPrefix + label);
                // Leave the whole section as is; its child fields have no data either.
                foreach (var d in section.Descendants<SdtElement>()) handled.Add(d);
                continue;
            }

            string fullKey = pathPrefix + name;
            foreach (var k in rootData.Keys.Where(k => k.StartsWith(fullKey + "[", StringComparison.OrdinalIgnoreCase)))
                used.Add(k);

            var content = GetSdtContent(section);
            var items = content?.Elements<SdtElement>().Where(IsRepeatingItem).ToList() ?? [];
            if (items.Count == 0)
            {
                Console.WriteLine($"  WARNING: repeating section '{fullKey}' has no repeating item (left unchanged)");
                continue;
            }

            if (array.GetArrayLength() == 0)
            {
                section.Remove(); // nothing to show
                continue;
            }

            var template = items[0];
            foreach (var extra in items.Skip(1)) extra.Remove();

            int i = 0;
            foreach (var element in array.EnumerateArray())
            {
                var clone = (SdtElement)template.CloneNode(true);
                clone.SdtProperties?.RemoveAllChildren<ShowingPlaceholder>();
                MakeCloneUnique(clone, isFirst: i == 0);

                string itemPrefix = $"{fullKey}[{i}].";
                created += ExpandRepeatingSections(clone, element, itemPrefix, rootData, used, unmatched, handled);

                // Fill this item's own controls from the element's properties.
                var itemUnmatched = new List<string>();
                ReplaceControls(clone, FlattenToDictionary(element), new HashSet<string>(), itemUnmatched, handled);
                unmatched.AddRange(itemUnmatched.Select(u => itemPrefix + u));

                handled.Add(clone);
                foreach (var d in clone.Descendants<SdtElement>()) handled.Add(d);

                template.InsertBeforeSelf(clone);
                created++;
                i++;
            }

            template.Remove();
        }

        return created;
    }

    /// <summary>Avoids duplicate ids in cloned content, which make Word offer to repair the file.</summary>
    private static void MakeCloneUnique(SdtElement clone, bool isFirst)
    {
        foreach (var id in clone.Descendants<SdtId>()) // includes the clone's own sdtPr
            id.Val = Random.Shared.Next(1, int.MaxValue);

        if (isFirst) return;

        foreach (var p in clone.Descendants<Paragraph>())
        {
            p.ParagraphId = null;
            p.TextId = null;
        }
        foreach (var tr in clone.Descendants<TableRow>())
        {
            tr.ParagraphId = null;
            tr.TextId = null;
        }

        foreach (var b in clone.Descendants<BookmarkStart>().ToList()) b.Remove();
        foreach (var b in clone.Descendants<BookmarkEnd>().ToList()) b.Remove();
    }

    // ---------------------------------------------------------------- Plain controls

    private static int ReplaceControls(OpenXmlElement root, Dictionary<string, string> data,
        HashSet<string> used, List<string> unmatched, HashSet<SdtElement> handled)
    {
        int count = 0;

        // Reverse document order so nested controls are handled before their parents.
        var controls = root.Descendants<SdtElement>().Reverse().ToList();

        foreach (var sdt in controls)
        {
            if (sdt.Parent is null) continue; // already removed with an outer control
            if (handled.Contains(sdt)) continue; // filled while expanding a repeating section

            var props = sdt.SdtProperties;
            if (props is null) continue;

            // Repeating sections/items are containers, never text fields.
            if (IsRepeatingSection(sdt) || IsRepeatingItem(sdt)) continue;

            // Leave checkboxes (w14:checkbox) and similar non-text controls alone.
            if (props.Descendants().Any(e => e.LocalName == "checkbox")) continue;

            var (tag, alias) = GetLabels(sdt);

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
