using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;

namespace WordToPdf.Pdf;

/// <summary>WordprocessingML namespaces and small XML helpers.</summary>
internal static class W
{
    public static readonly XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public static readonly XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    public static readonly XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public static readonly XNamespace pr = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>Value of a w:-namespaced attribute.</summary>
    public static string? Attr(this XElement? e, string name) => e?.Attribute(w + name)?.Value;

    /// <summary>First child element in the w: namespace.</summary>
    public static XElement? Child(this XElement? e, string name) => e?.Element(w + name);

    /// <summary>Reads a toggle property such as w:b (absent = null, present without val = true).</summary>
    public static bool? OnOff(this XElement? e)
    {
        if (e == null) return null;
        string? v = e.Attribute(w + "val")?.Value;
        if (v == null) return true;
        return !(v == "0" || v.Equals("false", StringComparison.OrdinalIgnoreCase)
                 || v.Equals("off", StringComparison.OrdinalIgnoreCase));
    }

    public static double? Num(string? s)
    {
        if (s == null) return null;
        return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : null;
    }

    /// <summary>A w: attribute holding twentieths of a point, returned in points.</summary>
    public static double? TwipsAttr(this XElement? e, string name)
    {
        var n = Num(e.Attr(name));
        return n.HasValue ? n.Value / 20.0 : null;
    }
}

internal sealed record PackageRel(string Id, string Type, string Target, bool External);

/// <summary>Read-only access to the parts of a .docx (an Open Packaging Convention ZIP file).</summary>
internal sealed class DocxPackage : IDisposable
{
    private readonly ZipArchive _zip;
    private readonly Dictionary<string, ZipArchiveEntry> _entries = new(StringComparer.OrdinalIgnoreCase);

    public string MainPartPath { get; }

    public DocxPackage(string path)
    {
        _zip = ZipFile.OpenRead(path);
        foreach (var e in _zip.Entries)
            _entries[e.FullName.Replace('\\', '/')] = e;

        MainPartPath = "word/document.xml";
        var rels = LoadRels("");
        var main = rels.Values.FirstOrDefault(r => r.Type.EndsWith("/officeDocument", StringComparison.Ordinal));
        if (main != null) MainPartPath = main.Target;
    }

    public bool Has(string partPath) => _entries.ContainsKey(partPath.TrimStart('/'));

    public XDocument? LoadXml(string partPath)
    {
        if (!_entries.TryGetValue(partPath.TrimStart('/'), out var entry)) return null;
        using var s = entry.Open();
        return XDocument.Load(s, LoadOptions.PreserveWhitespace);
    }

    public byte[]? ReadBytes(string partPath)
    {
        if (!_entries.TryGetValue(partPath.TrimStart('/'), out var entry)) return null;
        using var s = entry.Open();
        using var ms = new MemoryStream();
        s.CopyTo(ms);
        return ms.ToArray();
    }

    /// <summary>Relationships of a part ("" for the package itself), keyed by relationship id.</summary>
    public Dictionary<string, PackageRel> LoadRels(string partPath)
    {
        var result = new Dictionary<string, PackageRel>(StringComparer.Ordinal);

        string relsPath;
        if (partPath.Length == 0)
            relsPath = "_rels/.rels";
        else
        {
            int slash = partPath.LastIndexOf('/');
            string dir = slash >= 0 ? partPath[..(slash + 1)] : "";
            string file = slash >= 0 ? partPath[(slash + 1)..] : partPath;
            relsPath = dir + "_rels/" + file + ".rels";
        }

        var doc = LoadXml(relsPath);
        if (doc?.Root == null) return result;

        foreach (var e in doc.Root.Elements(W.pr + "Relationship"))
        {
            string? id = (string?)e.Attribute("Id");
            string? type = (string?)e.Attribute("Type");
            string? target = (string?)e.Attribute("Target");
            if (id == null || type == null || target == null) continue;
            bool external = string.Equals((string?)e.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
            string resolved = external ? target : ResolveTarget(partPath, target);
            result[id] = new PackageRel(id, type, resolved, external);
        }
        return result;
    }

    /// <summary>Resolves a relationship target relative to the part that owns it.</summary>
    public static string ResolveTarget(string basePartPath, string target)
    {
        if (target.StartsWith('/')) return target.TrimStart('/');

        var parts = new List<string>();
        int slash = basePartPath.LastIndexOf('/');
        if (slash >= 0)
            parts.AddRange(basePartPath[..slash].Split('/', StringSplitOptions.RemoveEmptyEntries));

        foreach (var seg in target.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (seg == ".") continue;
            if (seg == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else parts.Add(seg);
        }
        return string.Join('/', parts);
    }

    public void Dispose() => _zip.Dispose();
}

/// <summary>Theme fonts (used when a run names a theme font such as minorHAnsi).</summary>
internal sealed class ThemeFonts
{
    public string Major { get; private set; } = "Calibri Light";
    public string Minor { get; private set; } = "Calibri";

    public static ThemeFonts Load(DocxPackage pkg, string mainPartPath)
    {
        var t = new ThemeFonts();
        var rels = pkg.LoadRels(mainPartPath);
        var themeRel = rels.Values.FirstOrDefault(r => r.Type.EndsWith("/theme", StringComparison.Ordinal));
        string themePath = themeRel?.Target ?? "word/theme/theme1.xml";
        var doc = pkg.LoadXml(themePath);
        if (doc?.Root == null) return t;

        string? major = doc.Descendants(W.a + "majorFont").Elements(W.a + "latin").Select(e => (string?)e.Attribute("typeface")).FirstOrDefault();
        string? minor = doc.Descendants(W.a + "minorFont").Elements(W.a + "latin").Select(e => (string?)e.Attribute("typeface")).FirstOrDefault();
        if (!string.IsNullOrEmpty(major)) t.Major = major;
        if (!string.IsNullOrEmpty(minor)) t.Minor = minor;
        return t;
    }
}
