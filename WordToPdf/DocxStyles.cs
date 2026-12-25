using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace WordToPdf.Pdf;

internal sealed record TabStop(double Pos, string Align, string Leader);

internal sealed record BorderVal(bool None, double Width, string? Color);

/// <summary>Run (character) formatting; null means "not specified".</summary>
internal sealed class RunFmt
{
    public string? Font;
    public double? Size;           // points
    public bool? Bold, Italic, Strike, Caps, SmallCaps, Underline, Vanish;
    public string? Color;          // rrggbb
    public string? Highlight;      // rrggbb (highlight or shading)
    public int? Rise;              // 1 superscript, -1 subscript, 0 baseline

    public void Overlay(RunFmt? o)
    {
        if (o == null) return;
        Font = o.Font ?? Font;
        Size = o.Size ?? Size;
        Bold = o.Bold ?? Bold;
        Italic = o.Italic ?? Italic;
        Strike = o.Strike ?? Strike;
        Caps = o.Caps ?? Caps;
        SmallCaps = o.SmallCaps ?? SmallCaps;
        Underline = o.Underline ?? Underline;
        Vanish = o.Vanish ?? Vanish;
        Color = o.Color ?? Color;
        Highlight = o.Highlight ?? Highlight;
        Rise = o.Rise ?? Rise;
    }

    public RunFmt Clone()
    {
        var c = new RunFmt();
        c.Overlay(this);
        return c;
    }

    public static RunFmt Parse(XElement? rPr, ThemeFonts theme)
    {
        var f = new RunFmt();
        if (rPr == null) return f;

        var fonts = rPr.Child("rFonts");
        if (fonts != null)
        {
            string? name = fonts.Attr("ascii") ?? fonts.Attr("hAnsi");
            string? themeName = fonts.Attr("asciiTheme") ?? fonts.Attr("hAnsiTheme");
            if (themeName != null)
                name = themeName.Contains("major", StringComparison.OrdinalIgnoreCase) ? theme.Major : theme.Minor;
            f.Font = name;
        }

        var sz = W.Num(rPr.Child("sz").Attr("val"));
        if (sz.HasValue) f.Size = sz.Value / 2.0;

        f.Bold = rPr.Child("b").OnOff();
        f.Italic = rPr.Child("i").OnOff();
        f.Strike = rPr.Child("strike").OnOff() ?? rPr.Child("dstrike").OnOff();
        f.Caps = rPr.Child("caps").OnOff();
        f.SmallCaps = rPr.Child("smallCaps").OnOff();
        f.Vanish = rPr.Child("vanish").OnOff();

        var u = rPr.Child("u");
        if (u != null)
        {
            string? v = u.Attr("val");
            f.Underline = !(v != null && v.Equals("none", StringComparison.OrdinalIgnoreCase));
        }

        string? color = rPr.Child("color").Attr("val");
        if (color != null && !color.Equals("auto", StringComparison.OrdinalIgnoreCase) && color.Length == 6)
            f.Color = color.ToUpperInvariant();

        string? hl = rPr.Child("highlight").Attr("val");
        if (hl != null) f.Highlight = HighlightColor(hl);

        if (f.Highlight == null)
        {
            string? fill = rPr.Child("shd").Attr("fill");
            if (fill != null && fill.Length == 6 && !fill.Equals("auto", StringComparison.OrdinalIgnoreCase))
                f.Highlight = fill.ToUpperInvariant();
        }

        string? va = rPr.Child("vertAlign").Attr("val");
        if (va != null)
            f.Rise = va == "superscript" ? 1 : va == "subscript" ? -1 : 0;

        return f;
    }

    private static string? HighlightColor(string name) => name switch
    {
        "yellow" => "FFFF00",
        "green" => "00FF00",
        "cyan" => "00FFFF",
        "magenta" => "FF00FF",
        "blue" => "0000FF",
        "red" => "FF0000",
        "darkBlue" => "000080",
        "darkCyan" => "008080",
        "darkGreen" => "008000",
        "darkMagenta" => "800080",
        "darkRed" => "800000",
        "darkYellow" => "808000",
        "darkGray" => "808080",
        "lightGray" => "C0C0C0",
        "black" => "000000",
        "white" => "FFFFFF",
        _ => null
    };
}

/// <summary>Paragraph formatting; null means "not specified". Lengths are in points.</summary>
internal sealed class ParaFmt
{
    public string? Jc;                  // left, center, right, both
    public double? IndLeft, IndRight;
    public double? IndFirst;           // positive = first line indent, negative = hanging
    public double? Before, After;
    public double? LineVal;            // raw w:line value (240 = single when rule is auto)
    public string? LineRule;           // auto, exact, atLeast
    public bool? KeepNext, KeepLines, PageBreakBefore, ContextualSpacing;
    public int? NumId, Ilvl;
    public List<TabStop>? Tabs;
    public string? Fill;
    public Dictionary<string, BorderVal>? Borders;
    public RunFmt? MarkRun;

    public void Overlay(ParaFmt? o)
    {
        if (o == null) return;
        Jc = o.Jc ?? Jc;
        IndLeft = o.IndLeft ?? IndLeft;
        IndRight = o.IndRight ?? IndRight;
        IndFirst = o.IndFirst ?? IndFirst;
        Before = o.Before ?? Before;
        After = o.After ?? After;
        LineVal = o.LineVal ?? LineVal;
        LineRule = o.LineRule ?? LineRule;
        KeepNext = o.KeepNext ?? KeepNext;
        KeepLines = o.KeepLines ?? KeepLines;
        PageBreakBefore = o.PageBreakBefore ?? PageBreakBefore;
        ContextualSpacing = o.ContextualSpacing ?? ContextualSpacing;
        NumId = o.NumId ?? NumId;
        Ilvl = o.Ilvl ?? Ilvl;
        Fill = o.Fill ?? Fill;

        if (o.Borders != null)
        {
            Borders = Borders != null ? new Dictionary<string, BorderVal>(Borders) : new();
            foreach (var kv in o.Borders) Borders[kv.Key] = kv.Value;
        }

        if (o.MarkRun != null)
        {
            MarkRun = MarkRun?.Clone() ?? new RunFmt();
            MarkRun.Overlay(o.MarkRun);
        }

        if (o.Tabs != null)
        {
            var list = Tabs != null ? new List<TabStop>(Tabs) : new List<TabStop>();
            foreach (var t in o.Tabs)
            {
                list.RemoveAll(x => Math.Abs(x.Pos - t.Pos) < 0.5);
                if (t.Align != "clear") list.Add(t);
            }
            Tabs = list;
        }
    }

    public ParaFmt Clone()
    {
        var c = new ParaFmt();
        c.Overlay(this);
        return c;
    }

    public static ParaFmt Parse(XElement? pPr, ThemeFonts theme)
    {
        var f = new ParaFmt();
        if (pPr == null) return f;

        string? jc = pPr.Child("jc").Attr("val");
        if (jc != null)
            f.Jc = jc switch
            {
                "center" => "center",
                "right" or "end" => "right",
                "both" or "distribute" or "thaiDistribute" => "both",
                _ => "left"
            };

        var ind = pPr.Child("ind");
        if (ind != null)
        {
            f.IndLeft = ind.TwipsAttr("left") ?? ind.TwipsAttr("start");
            f.IndRight = ind.TwipsAttr("right") ?? ind.TwipsAttr("end");
            double? hanging = ind.TwipsAttr("hanging");
            double? first = ind.TwipsAttr("firstLine");
            if (hanging.HasValue) f.IndFirst = -hanging.Value;
            else if (first.HasValue) f.IndFirst = first.Value;
        }

        var sp = pPr.Child("spacing");
        if (sp != null)
        {
            f.Before = sp.TwipsAttr("before");
            f.After = sp.TwipsAttr("after");
            if (sp.Attr("beforeAutospacing") is "1" or "true") f.Before = 14;
            if (sp.Attr("afterAutospacing") is "1" or "true") f.After = 14;
            f.LineVal = W.Num(sp.Attr("line"));
            f.LineRule = sp.Attr("lineRule") ?? (f.LineVal.HasValue ? "auto" : null);
        }

        f.KeepNext = pPr.Child("keepNext").OnOff();
        f.KeepLines = pPr.Child("keepLines").OnOff();
        f.PageBreakBefore = pPr.Child("pageBreakBefore").OnOff();
        f.ContextualSpacing = pPr.Child("contextualSpacing").OnOff();

        var numPr = pPr.Child("numPr");
        if (numPr != null)
        {
            var id = W.Num(numPr.Child("numId").Attr("val"));
            var lvl = W.Num(numPr.Child("ilvl").Attr("val"));
            if (id.HasValue) f.NumId = (int)id.Value;
            if (lvl.HasValue) f.Ilvl = (int)lvl.Value;
        }

        var tabs = pPr.Child("tabs");
        if (tabs != null)
        {
            f.Tabs = new List<TabStop>();
            foreach (var t in tabs.Elements(W.w + "tab"))
            {
                double? pos = t.TwipsAttr("pos");
                if (!pos.HasValue) continue;
                f.Tabs.Add(new TabStop(pos.Value, t.Attr("val") ?? "left", t.Attr("leader") ?? "none"));
            }
        }

        string? fill = pPr.Child("shd").Attr("fill");
        if (fill != null && fill.Length == 6 && !fill.Equals("auto", StringComparison.OrdinalIgnoreCase))
            f.Fill = fill.ToUpperInvariant();

        var bdr = pPr.Child("pBdr");
        if (bdr != null) f.Borders = DocxStyleSheet.ParseBorders(bdr);

        var markRPr = pPr.Child("rPr");
        if (markRPr != null) f.MarkRun = RunFmt.Parse(markRPr, theme);

        return f;
    }
}

internal sealed class StyleDef
{
    public string Id = "";
    public string Type = "paragraph";
    public string? BasedOn;
    public bool IsDefault;
    public ParaFmt P = new();
    public RunFmt R = new();
    public XElement? TblPr;
}

internal sealed class TableStyleInfo
{
    public Dictionary<string, BorderVal> Borders { get; } = new();
    public double? MarginLeft, MarginRight, MarginTop, MarginBottom;
}

/// <summary>Resolves style inheritance (docDefaults, basedOn chains) for paragraphs, runs and tables.</summary>
internal sealed class DocxStyleSheet
{
    private readonly Dictionary<string, StyleDef> _styles = new(StringComparer.Ordinal);
    private readonly RunFmt _defRun = new();
    private readonly ParaFmt _defPara = new();
    private readonly ThemeFonts _theme;
    private readonly Dictionary<string, (ParaFmt, RunFmt)> _paraCache = new();
    private readonly Dictionary<string, RunFmt> _charCache = new();
    private string? _defaultParaStyle, _defaultTableStyle;

    public ThemeFonts Theme => _theme;

    public DocxStyleSheet(XDocument? stylesDoc, ThemeFonts theme)
    {
        _theme = theme;
        var root = stylesDoc?.Root;
        if (root == null) return;

        var dd = root.Child("docDefaults");
        if (dd != null)
        {
            _defRun.Overlay(RunFmt.Parse(dd.Child("rPrDefault").Child("rPr"), theme));
            _defPara.Overlay(ParaFmt.Parse(dd.Child("pPrDefault").Child("pPr"), theme));
        }

        foreach (var s in root.Elements(W.w + "style"))
        {
            string? id = s.Attr("styleId");
            if (id == null) continue;
            var def = new StyleDef
            {
                Id = id,
                Type = s.Attr("type") ?? "paragraph",
                BasedOn = s.Child("basedOn").Attr("val"),
                IsDefault = s.Attr("default") is "1" or "true",
                P = ParaFmt.Parse(s.Child("pPr"), theme),
                R = RunFmt.Parse(s.Child("rPr"), theme),
                TblPr = s.Child("tblPr")
            };
            _styles[id] = def;
            if (def.IsDefault && def.Type == "paragraph") _defaultParaStyle = id;
            if (def.IsDefault && def.Type == "table") _defaultTableStyle = id;
        }
    }

    private IEnumerable<StyleDef> Chain(string? id)
    {
        // Returns the chain from the base-most style down to the requested style.
        var stack = new List<StyleDef>();
        var seen = new HashSet<string>();
        while (id != null && _styles.TryGetValue(id, out var s) && seen.Add(id))
        {
            stack.Add(s);
            id = s.BasedOn;
        }
        stack.Reverse();
        return stack;
    }

    /// <summary>The table style used by a table: its w:tblStyle, or the document's default table style.</summary>
    public string? EffectiveTableStyle(string? tblStyleId) => tblStyleId ?? _defaultTableStyle;

    /// <summary>
    /// Paragraph and run formatting contributed by defaults, the enclosing table's style (when the
    /// paragraph is in a table) and the paragraph style, applied in that order (ECMA-376 §17.7.2).
    /// </summary>
    public (ParaFmt Para, RunFmt Run) ResolveParagraph(string? styleId, string? tableStyleId = null)
    {
        styleId ??= _defaultParaStyle;
        string key = (styleId ?? "") + "\u0001" + (tableStyleId ?? "");
        if (_paraCache.TryGetValue(key, out var cached)) return (cached.Item1.Clone(), cached.Item2.Clone());

        var p = _defPara.Clone();
        var r = _defRun.Clone();
        foreach (var s in Chain(tableStyleId))
        {
            p.Overlay(s.P);
            r.Overlay(s.R);
        }
        foreach (var s in Chain(styleId))
        {
            p.Overlay(s.P);
            r.Overlay(s.R);
        }
        _paraCache[key] = (p, r);
        return (p.Clone(), r.Clone());
    }

    public RunFmt ResolveCharStyle(string? styleId)
    {
        if (styleId == null) return new RunFmt();
        if (_charCache.TryGetValue(styleId, out var c)) return c.Clone();
        var r = new RunFmt();
        foreach (var s in Chain(styleId)) r.Overlay(s.R);
        _charCache[styleId] = r;
        return r.Clone();
    }

    public TableStyleInfo ResolveTable(string? styleId)
    {
        var info = new TableStyleInfo();
        styleId ??= _defaultTableStyle;

        // Walk from the most specific style up so the first value found wins.
        var chain = Chain(styleId).Reverse().ToList();
        foreach (var s in chain)
        {
            var tblPr = s.TblPr;
            if (tblPr == null) continue;

            foreach (var kv in ParseBorders(tblPr.Child("tblBorders")))
                info.Borders.TryAdd(kv.Key, kv.Value);

            var mar = tblPr.Child("tblCellMar");
            if (mar != null)
            {
                info.MarginLeft ??= mar.Child("left").TwipsAttr("w") ?? mar.Child("start").TwipsAttr("w");
                info.MarginRight ??= mar.Child("right").TwipsAttr("w") ?? mar.Child("end").TwipsAttr("w");
                info.MarginTop ??= mar.Child("top").TwipsAttr("w");
                info.MarginBottom ??= mar.Child("bottom").TwipsAttr("w");
            }
        }
        return info;
    }

    /// <summary>Parses a border container (w:pBdr, w:tblBorders, w:tcBorders) keyed by side name.</summary>
    public static Dictionary<string, BorderVal> ParseBorders(XElement? container)
    {
        var d = new Dictionary<string, BorderVal>();
        if (container == null) return d;

        foreach (var e in container.Elements())
        {
            string side = e.Name.LocalName;
            if (side == "start") side = "left";
            else if (side == "end") side = "right";
            if (side is not ("top" or "left" or "bottom" or "right" or "insideH" or "insideV")) continue;

            string? val = e.Attr("val");
            bool none = val == null || val is "nil" or "none";
            double sz = (W.Num(e.Attr("sz")) ?? 4) / 8.0; // eighths of a point
            string? color = e.Attr("color");
            if (color != null && (color.Equals("auto", StringComparison.OrdinalIgnoreCase) || color.Length != 6)) color = null;
            d[side] = new BorderVal(none, Math.Max(0.25, sz), color?.ToUpperInvariant());
        }
        return d;
    }
}

internal sealed class NumLevel
{
    public string Fmt = "decimal";
    public string Text = "%1.";
    public int Start = 1;
    public string Suff = "tab";
    public ParaFmt P = new();
    public RunFmt R = new();
}

/// <summary>numbering.xml: list definitions and the running counters used while laying out a document.</summary>
internal sealed class DocxNumbering
{
    private readonly Dictionary<int, Dictionary<int, NumLevel>> _abstract = new();
    private readonly Dictionary<int, int> _numToAbstract = new();
    private readonly Dictionary<(int num, int lvl), int> _startOverride = new();
    private readonly Dictionary<int, int[]> _counters = new();
    private readonly Dictionary<int, bool[]> _started = new();

    public DocxNumbering(XDocument? doc, ThemeFonts theme)
    {
        var root = doc?.Root;
        if (root == null) return;

        foreach (var an in root.Elements(W.w + "abstractNum"))
        {
            var id = W.Num(an.Attr("abstractNumId"));
            if (!id.HasValue) continue;
            var levels = new Dictionary<int, NumLevel>();
            foreach (var lvl in an.Elements(W.w + "lvl"))
            {
                var il = W.Num(lvl.Attr("ilvl"));
                if (!il.HasValue) continue;
                var nl = new NumLevel
                {
                    Fmt = lvl.Child("numFmt").Attr("val") ?? "decimal",
                    Text = lvl.Child("lvlText").Attr("val") ?? "",
                    Start = (int)(W.Num(lvl.Child("start").Attr("val")) ?? 1),
                    Suff = lvl.Child("suff").Attr("val") ?? "tab",
                    P = ParaFmt.Parse(lvl.Child("pPr"), theme),
                    R = RunFmt.Parse(lvl.Child("rPr"), theme)
                };
                levels[(int)il.Value] = nl;
            }
            _abstract[(int)id.Value] = levels;
        }

        foreach (var num in root.Elements(W.w + "num"))
        {
            var nid = W.Num(num.Attr("numId"));
            var aid = W.Num(num.Child("abstractNumId").Attr("val"));
            if (!nid.HasValue || !aid.HasValue) continue;
            _numToAbstract[(int)nid.Value] = (int)aid.Value;

            foreach (var ov in num.Elements(W.w + "lvlOverride"))
            {
                var il = W.Num(ov.Attr("ilvl"));
                var so = W.Num(ov.Child("startOverride").Attr("val"));
                if (il.HasValue && so.HasValue) _startOverride[((int)nid.Value, (int)il.Value)] = (int)so.Value;
            }
        }
    }

    public NumLevel? GetLevel(int numId, int ilvl)
    {
        if (!_numToAbstract.TryGetValue(numId, out int aid)) return null;
        if (!_abstract.TryGetValue(aid, out var levels)) return null;
        return levels.TryGetValue(ilvl, out var l) ? l : null;
    }

    /// <summary>Advances the counters for a list paragraph and returns its label text.</summary>
    public string NextLabel(int numId, int ilvl, NumLevel level)
    {
        if (!_counters.TryGetValue(numId, out var counters))
        {
            counters = new int[9];
            _counters[numId] = counters;
            _started[numId] = new bool[9];
        }
        var started = _started[numId];
        ilvl = Math.Clamp(ilvl, 0, 8);

        if (!started[ilvl])
        {
            int start = _startOverride.TryGetValue((numId, ilvl), out int so) ? so : level.Start;
            counters[ilvl] = start;
            started[ilvl] = true;
        }
        else
        {
            counters[ilvl]++;
        }

        for (int d = ilvl + 1; d < 9; d++) started[d] = false; // restart deeper levels

        if (level.Fmt == "bullet")
            return MapBulletText(level.Text);

        var sb = new StringBuilder(level.Text);
        for (int l = 0; l <= 8; l++)
        {
            string token = "%" + (l + 1).ToString(CultureInfo.InvariantCulture);
            if (!level.Text.Contains(token, StringComparison.Ordinal)) continue;

            int value = started[l] ? counters[l] : (GetLevel(numId, l)?.Start ?? 1);
            string fmt = l == ilvl ? level.Fmt : (GetLevel(numId, l)?.Fmt ?? "decimal");
            sb.Replace(token, FormatNumber(value, fmt));
        }
        return sb.ToString();
    }

    private static string MapBulletText(string text)
    {
        if (string.IsNullOrEmpty(text)) return "•";
        char c = text[0];
        // Symbol/Wingdings bullets live in the private-use area (U+F000..U+F0FF).
        if (c >= '' && c <= '') return "•";
        return text;
    }

    public static string FormatNumber(int n, string fmt)
    {
        switch (fmt)
        {
            case "decimalZero": return n < 10 ? "0" + n : n.ToString(CultureInfo.InvariantCulture);
            case "lowerLetter": return Letters(n, false);
            case "upperLetter": return Letters(n, true);
            case "lowerRoman": return Roman(n).ToLowerInvariant();
            case "upperRoman": return Roman(n);
            case "none": return "";
            case "bullet": return "•";
            default: return n.ToString(CultureInfo.InvariantCulture);
        }
    }

    private static string Letters(int n, bool upper)
    {
        if (n < 1) n = 1;
        var sb = new StringBuilder();
        int rep = (n - 1) / 26 + 1;
        char c = (char)((upper ? 'A' : 'a') + (n - 1) % 26);
        for (int i = 0; i < rep; i++) sb.Append(c);
        return sb.ToString();
    }

    private static string Roman(int n)
    {
        if (n < 1 || n > 3999) return n.ToString(CultureInfo.InvariantCulture);
        int[] v = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
        string[] s = { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
        var sb = new StringBuilder();
        for (int i = 0; i < v.Length; i++)
            while (n >= v[i]) { sb.Append(s[i]); n -= v[i]; }
        return sb.ToString();
    }
}
