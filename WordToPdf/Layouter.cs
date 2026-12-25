using System.Globalization;
using System.Xml.Linq;

namespace WordToPdf.Pdf;

/// <summary>Document-wide state shared by all parts: styles, numbering, images and PDF resources.</summary>
internal sealed class DocContext
{
    public DocxPackage Pkg { get; }
    public DocxStyleSheet Styles { get; }
    public DocxNumbering Numbering { get; }
    public PdfResources Res { get; } = new();
    public double DefaultTab { get; } = 36;

    private readonly Dictionary<string, PdfImage?> _images = new(StringComparer.OrdinalIgnoreCase);

    public DocContext(DocxPackage pkg)
    {
        Pkg = pkg;
        var theme = ThemeFonts.Load(pkg, pkg.MainPartPath);
        var rels = pkg.LoadRels(pkg.MainPartPath);

        string StylesPath() => rels.Values.FirstOrDefault(r => r.Type.EndsWith("/styles", StringComparison.Ordinal))?.Target ?? "word/styles.xml";
        string NumberingPath() => rels.Values.FirstOrDefault(r => r.Type.EndsWith("/numbering", StringComparison.Ordinal))?.Target ?? "word/numbering.xml";
        string SettingsPath() => rels.Values.FirstOrDefault(r => r.Type.EndsWith("/settings", StringComparison.Ordinal))?.Target ?? "word/settings.xml";

        Styles = new DocxStyleSheet(pkg.LoadXml(StylesPath()), theme);
        Numbering = new DocxNumbering(pkg.LoadXml(NumberingPath()), theme);

        var settings = pkg.LoadXml(SettingsPath());
        var tab = settings?.Root?.Child("defaultTabStop").TwipsAttr("val");
        if (tab.HasValue && tab.Value > 1) DefaultTab = tab.Value;
    }

    public PdfImage? GetImage(string partPath)
    {
        if (_images.TryGetValue(partPath, out var cached)) return cached;
        var bytes = Pkg.ReadBytes(partPath);
        var img = bytes == null ? null : ImageDecoder.Decode(bytes);
        _images[partPath] = img;
        return img;
    }
}

/// <summary>Per-part layout settings: relationships of the part being laid out and field values.</summary>
internal sealed class LayoutEnv
{
    public DocContext Doc { get; }
    public Dictionary<string, PackageRel> Rels { get; }
    public int PageNumber { get; set; } = 1;
    public int TotalPages { get; set; } = 1;

    /// <summary>Style of the table whose cell is being laid out (null outside tables).</summary>
    public string? TableStyleId { get; set; }

    public LayoutEnv(DocContext doc, Dictionary<string, PackageRel> rels)
    {
        Doc = doc;
        Rels = rels;
    }
}

internal static class Layouter
{
    // ---------------------------------------------------------------- blocks

    public static List<FlowItem> BuildBlocks(LayoutEnv env, IEnumerable<XElement> children, double width)
    {
        var items = new List<FlowItem>();
        foreach (var e in children) AddBlock(env, e, width, items);

        // Contextual spacing: no space between paragraphs of the same style.
        for (int i = 1; i < items.Count; i++)
        {
            if (items[i] is ParaItem cur && items[i - 1] is ParaItem prev
                && cur.Contextual && cur.StyleId == prev.StyleId)
            {
                prev.After = 0;
                cur.Before = 0;
            }
        }
        return items;
    }

    private static void AddBlock(LayoutEnv env, XElement e, double width, List<FlowItem> items)
    {
        if (e.Name == W.w + "p")
            items.Add(BuildParagraph(env, e, width));
        else if (e.Name == W.w + "tbl")
            items.Add(BuildTable(env, e, width));
        else if (e.Name == W.w + "sdt")
        {
            var content = e.Child("sdtContent");
            if (content != null)
                foreach (var x in content.Elements()) AddBlock(env, x, width, items);
        }
        else if (e.Name == W.w + "customXml" || e.Name == W.w + "ins")
        {
            foreach (var x in e.Elements()) AddBlock(env, x, width, items);
        }
    }

    // ------------------------------------------------------------- paragraphs

    private sealed class FieldState
    {
        public readonly System.Text.StringBuilder Instr = new();
        public bool InResult;
        public bool Skip;
    }

    private sealed class InlineState
    {
        public List<Token> Tokens = new();
        public Stack<FieldState> Fields = new();
        public RunFmt BaseRun = new();
        public double MaxWidth;
        public bool Skipping => Fields.Any(f => f.Skip);
    }

    public static TextStyle MakeStyle(RunFmt f)
    {
        var (asc, desc) = PdfFonts.LineMetrics(f.Font);
        return new(
            PdfFonts.Classify(f.Font), f.Bold == true, f.Italic == true, f.Underline == true, f.Strike == true,
            f.Size ?? 10, f.Color, f.Highlight, f.Rise ?? 0, asc, desc);
    }

    public static ParaItem BuildParagraph(LayoutEnv env, XElement p, double width)
    {
        var doc = env.Doc;
        var theme = doc.Styles.Theme;

        var pPr = p.Child("pPr");
        string? styleId = pPr.Child("pStyle").Attr("val");
        var (fmt, baseRun) = doc.Styles.ResolveParagraph(styleId, env.TableStyleId);
        var direct = ParaFmt.Parse(pPr, theme);

        // Numbering: level formatting sits between the style and the paragraph's direct formatting.
        int? numId = direct.NumId ?? fmt.NumId;
        int ilvl = direct.Ilvl ?? fmt.Ilvl ?? 0;
        NumLevel? level = null;
        if (numId is > 0) level = doc.Numbering.GetLevel(numId.Value, ilvl);
        if (level != null) fmt.Overlay(level.P);
        fmt.Overlay(direct);

        var state = new InlineState { BaseRun = baseRun, MaxWidth = width };

        // List label ("1.", "•", ...) followed by a tab, space or nothing.
        if (level != null && level.Fmt != "none")
        {
            string label = doc.Numbering.NextLabel(numId!.Value, ilvl, level);
            var lr = baseRun.Clone();
            var levelRun = level.R.Clone();
            if (level.Fmt == "bullet" && levelRun.Font != null &&
                (levelRun.Font.Contains("Symbol", StringComparison.OrdinalIgnoreCase)
                 || levelRun.Font.Contains("Wingdings", StringComparison.OrdinalIgnoreCase)))
                levelRun.Font = null;
            lr.Overlay(levelRun);
            lr.Underline = levelRun.Underline ?? false;
            var ls = MakeStyle(lr);
            if (label.Length > 0) state.Tokens.Add(Token.MakeText(label, ls));
            if (level.Suff == "tab") state.Tokens.Add(new Token { Kind = TokKind.Tab, Style = ls });
            else if (level.Suff == "space") state.Tokens.Add(Token.MakeSpace(1, ls));
        }

        CollectInline(env, p, state);

        double indL = fmt.IndLeft ?? 0;
        double indR = fmt.IndRight ?? 0;
        double indF = fmt.IndFirst ?? 0;

        // Scale pictures that are wider than the line.
        double lineWidth = Math.Max(20, width - indL - indR);
        foreach (var t in state.Tokens.Where(t => t.Kind == TokKind.Image && t.ImgW > lineWidth))
        {
            double k = lineWidth / t.ImgW;
            t.ImgW *= k;
            t.ImgH *= k;
            t.Width = t.ImgW;
        }

        double markSize = fmt.MarkRun?.Size ?? baseRun.Size ?? 10;
        var (markAsc, markDesc) = PdfFonts.LineMetrics(fmt.MarkRun?.Font ?? baseRun.Font);

        var lp = new LineParams
        {
            Width = width,
            IndL = indL,
            IndR = indR,
            IndF = indF,
            Jc = fmt.Jc ?? "left",
            Tabs = fmt.Tabs ?? new List<TabStop>(),
            DefaultTab = doc.DefaultTab,
            MarkSize = markSize,
            MarkAscent = markAsc,
            MarkDescent = markDesc,
            LineRule = fmt.LineRule ?? "auto",
            LineVal = fmt.LineVal ?? 240
        };

        var item = new ParaItem
        {
            Lines = LayoutLines(state.Tokens, lp),
            Before = fmt.Before ?? 0,
            After = fmt.After ?? 0,
            KeepLines = fmt.KeepLines == true,
            PageBreakBefore = fmt.PageBreakBefore == true,
            KeepNext = fmt.KeepNext == true,
            Contextual = fmt.ContextualSpacing == true,
            StyleId = styleId,
            Width = width,
            BoxLeft = Math.Min(indL, indL + indF),
            BoxRight = width - indR,
            Fill = fmt.Fill,
            Borders = fmt.Borders is { Count: > 0 } ? fmt.Borders : null
        };
        return item;
    }

    // ------------------------------------------------------------ inline content

    private static void CollectInline(LayoutEnv env, XElement container, InlineState st)
    {
        foreach (var e in container.Elements())
        {
            if (e.Name.Namespace == W.mc) continue;
            if (e.Name.Namespace != W.w) continue;

            switch (e.Name.LocalName)
            {
                case "r":
                    ProcessRun(env, e, st);
                    break;

                case "hyperlink":
                case "ins":
                case "smartTag":
                case "customXml":
                case "moveTo":
                case "dir":
                case "bdo":
                    CollectInline(env, e, st);
                    break;

                case "sdt":
                    {
                        var content = e.Child("sdtContent");
                        if (content != null) CollectInline(env, content, st);
                        break;
                    }

                case "fldSimple":
                    {
                        string instr = (e.Attr("instr") ?? "").Trim();
                        string? value = FieldValue(env, instr);
                        if (value != null)
                        {
                            var runFmt = st.BaseRun.Clone();
                            var firstRun = e.Element(W.w + "r");
                            runFmt.Overlay(RunFmt.Parse(firstRun.Child("rPr"), env.Doc.Styles.Theme));
                            AddText(st, value, MakeStyle(runFmt), runFmt);
                        }
                        else CollectInline(env, e, st);
                        break;
                    }

                    // w:del, w:moveFrom, proofing and bookmark markers produce no visible text.
            }
        }
    }

    private static string? FieldValue(LayoutEnv env, string instr)
    {
        string u = instr.TrimStart().ToUpperInvariant();
        if (u.StartsWith("PAGE", StringComparison.Ordinal)) return env.PageNumber.ToString(CultureInfo.InvariantCulture);
        if (u.StartsWith("NUMPAGES", StringComparison.Ordinal) || u.StartsWith("SECTIONPAGES", StringComparison.Ordinal))
            return env.TotalPages.ToString(CultureInfo.InvariantCulture);
        return null;
    }

    private static void ProcessRun(LayoutEnv env, XElement r, InlineState st)
    {
        var styles = env.Doc.Styles;
        var rPr = r.Child("rPr");
        var fmt = st.BaseRun.Clone();
        string? rs = rPr.Child("rStyle").Attr("val");
        if (rs != null) fmt.Overlay(styles.ResolveCharStyle(rs));
        fmt.Overlay(RunFmt.Parse(rPr, styles.Theme));
        if (fmt.Vanish == true) return;
        var style = MakeStyle(fmt);

        foreach (var c in r.Elements())
        {
            if (c.Name == W.mc + "AlternateContent")
            {
                var choice = c.Element(W.mc + "Choice") ?? c.Element(W.mc + "Fallback");
                var drawing = choice?.Descendants(W.w + "drawing").FirstOrDefault();
                if (drawing != null && !st.Skipping) ProcessDrawing(env, drawing, st);
                continue;
            }
            if (c.Name.Namespace != W.w) continue;

            switch (c.Name.LocalName)
            {
                case "t":
                    if (!st.Skipping && !(st.Fields.Count > 0 && !st.Fields.Peek().InResult))
                        AddText(st, c.Value, style, fmt);
                    break;

                case "instrText":
                    if (st.Fields.Count > 0 && !st.Fields.Peek().InResult)
                        st.Fields.Peek().Instr.Append(c.Value);
                    break;

                case "tab":
                    if (!st.Skipping) st.Tokens.Add(new Token { Kind = TokKind.Tab, Style = style });
                    break;

                case "br":
                    if (st.Skipping) break;
                    {
                        string? type = c.Attr("type");
                        st.Tokens.Add(new Token
                        {
                            Kind = type is "page" or "column" ? TokKind.PageBreak : TokKind.Break,
                            Style = style
                        });
                    }
                    break;

                case "cr":
                    if (!st.Skipping) st.Tokens.Add(new Token { Kind = TokKind.Break, Style = style });
                    break;

                case "noBreakHyphen":
                    if (!st.Skipping) st.Tokens.Add(Token.MakeText("-", style));
                    break;

                case "drawing":
                    if (!st.Skipping) ProcessDrawing(env, c, st);
                    break;

                case "fldChar":
                    {
                        string? type = c.Attr("fldCharType");
                        if (type == "begin")
                            st.Fields.Push(new FieldState());
                        else if (type == "separate" && st.Fields.Count > 0)
                        {
                            var f = st.Fields.Peek();
                            f.InResult = true;
                            string? value = FieldValue(env, f.Instr.ToString());
                            if (value != null)
                            {
                                f.Skip = true;
                                var parentSkipping = st.Fields.Skip(1).Any(x => x.Skip);
                                if (!parentSkipping) AddText(st, value, style, fmt, forceVisible: true);
                            }
                        }
                        else if (type == "end" && st.Fields.Count > 0)
                            st.Fields.Pop();
                        break;
                    }
            }
        }
    }

    private static void AddText(InlineState st, string text, TextStyle style, RunFmt fmt, bool forceVisible = false)
    {
        if (text.Length == 0) return;
        if (fmt.Caps == true || fmt.SmallCaps == true) text = text.ToUpperInvariant();
        text = text.Replace("\r", "").Replace('\n', ' ');

        int i = 0;
        while (i < text.Length)
        {
            if (text[i] == ' ')
            {
                int j = i;
                while (j < text.Length && text[j] == ' ') j++;
                st.Tokens.Add(Token.MakeSpace(j - i, style));
                i = j;
                continue;
            }

            if (text[i] == '\t')
            {
                st.Tokens.Add(new Token { Kind = TokKind.Tab, Style = style });
                i++;
                continue;
            }

            int k = i;
            while (k < text.Length && text[k] != ' ' && text[k] != '\t') k++;

            // Split the word after hyphens so long compounds can wrap there.
            int segStart = i;
            for (int m = i; m < k; m++)
            {
                bool breakHere = text[m] == '-' && m > i && m + 1 < k
                                 && char.IsLetterOrDigit(text[m - 1]) && char.IsLetter(text[m + 1]);
                if (breakHere)
                {
                    st.Tokens.Add(Token.MakeText(text.Substring(segStart, m + 1 - segStart), style, breakAfter: true));
                    segStart = m + 1;
                }
            }
            if (segStart < k)
                st.Tokens.Add(Token.MakeText(text.Substring(segStart, k - segStart), style));
            i = k;
        }
    }

    private static void ProcessDrawing(LayoutEnv env, XElement drawing, InlineState st)
    {
        var extent = drawing.Descendants(W.wp + "extent").FirstOrDefault();
        var blip = drawing.Descendants(W.a + "blip").FirstOrDefault();
        if (extent == null || blip == null) return;

        string? rid = (string?)blip.Attribute(W.r + "embed");
        if (rid == null || !env.Rels.TryGetValue(rid, out var rel) || rel.External) return;

        double? cx = W.Num((string?)extent.Attribute("cx"));
        double? cy = W.Num((string?)extent.Attribute("cy"));
        if (!cx.HasValue || !cy.HasValue || cx <= 0 || cy <= 0) return;

        var img = env.Doc.GetImage(rel.Target);
        if (img == null) return;

        double w = cx.Value / 12700.0, h = cy.Value / 12700.0; // EMU to points
        st.Tokens.Add(new Token
        {
            Kind = TokKind.Image, Image = img, ImgW = w, ImgH = h, Width = w, BreakAfter = true
        });
    }

    // ------------------------------------------------------------- line breaking

    private sealed class LineParams
    {
        public double Width, IndL, IndR, IndF, DefaultTab, MarkSize, LineVal;
        public double MarkAscent = 0.93, MarkDescent = 0.22;
        public string Jc = "left", LineRule = "auto";
        public List<TabStop> Tabs = new();
    }

    private static List<LineBox> LayoutLines(List<Token> tokens, LineParams lp)
    {
        var lines = new List<LineBox>();
        int i = 0;
        bool first = true, firstIter = true, emptyAfterBreak = false;

        while (i < tokens.Count || emptyAfterBreak || firstIter)
        {
            firstIter = false;
            emptyAfterBreak = false;

            double startX = lp.IndL + (first ? lp.IndF : 0);
            double endX = lp.Width - lp.IndR;
            if (endX - startX < 12) endX = startX + 12;
            double x = startX;

            var items = new List<Placed>();
            bool hasContent = false, forced = false, pageBreak = false, hasTab = false;

            while (i < tokens.Count)
            {
                var t = tokens[i];

                if (t.Kind == TokKind.Break) { i++; forced = true; break; }
                if (t.Kind == TokKind.PageBreak) { i++; forced = true; pageBreak = true; break; }

                if (t.Kind == TokKind.Space)
                {
                    items.Add(new Placed(t, x));
                    x += t.Width;
                    i++;
                    continue;
                }

                if (t.Kind == TokKind.Tab)
                {
                    var tab = MakeTab(tokens, i, x, endX, first, lp);
                    items.Add(new Placed(tab, x));
                    x += tab.Width;
                    i++;
                    hasContent = true;
                    hasTab = true;
                    continue;
                }

                // A unit is a run of tokens with no break opportunity between them.
                int j = i;
                double uw = 0;
                while (j < tokens.Count && (tokens[j].Kind == TokKind.Text || tokens[j].Kind == TokKind.Image))
                {
                    uw += tokens[j].Width;
                    j++;
                    if (tokens[j - 1].BreakAfter) break;
                }

                if (x + uw <= endX + 0.01)
                {
                    for (int k = i; k < j; k++)
                    {
                        items.Add(new Placed(tokens[k], x));
                        x += tokens[k].Width;
                    }
                    i = j;
                    hasContent = true;
                    continue;
                }

                if (hasContent) break; // wrap: the unit starts the next line

                // Nothing on this line yet and the unit is too wide: place what fits.
                bool placedAny = false;
                for (int k = i; k < j; k++)
                {
                    var tk = tokens[k];
                    if (x + tk.Width <= endX + 0.01)
                    {
                        items.Add(new Placed(tk, x));
                        x += tk.Width;
                        placedAny = true;
                        i = k + 1;
                        hasContent = true;
                        continue;
                    }

                    if (placedAny) break;

                    if (tk.Kind == TokKind.Text && tk.Text.Length > 1 && tk.Style != null)
                    {
                        int n = 1;
                        while (n < tk.Text.Length - 1 && x + tk.Style.Measure(tk.Text.Substring(0, n + 1)) <= endX + 0.01) n++;
                        var head = Token.MakeText(tk.Text.Substring(0, n), tk.Style);
                        var tail = Token.MakeText(tk.Text.Substring(n), tk.Style, tk.BreakAfter);
                        items.Add(new Placed(head, x));
                        x += head.Width;
                        tokens[k] = tail;
                        i = k;
                    }
                    else
                    {
                        items.Add(new Placed(tk, x));
                        x += tk.Width;
                        i = k + 1;
                    }
                    hasContent = true;
                    break;
                }
            }

            // Spaces that hang at the end of a line do not count towards its width.
            while (items.Count > 0 && items[^1].Tok.Kind == TokKind.Space) items.RemoveAt(items.Count - 1);
            double contentRight = items.Count > 0 ? items[^1].X + items[^1].Tok.Width : startX;

            bool lastLine = i >= tokens.Count;
            double shift = 0;
            if (lp.Jc == "center") shift = (endX - contentRight) / 2;
            else if (lp.Jc == "right") shift = endX - contentRight;
            else if (lp.Jc == "both" && !lastLine && !forced && !hasTab && items.Count > 0)
            {
                double extra = endX - contentRight;
                int spaces = items.Where(p => p.Tok.Kind == TokKind.Space).Sum(p => p.Tok.Text.Length);
                if (spaces > 0 && extra > 0)
                {
                    double per = extra / spaces, add = 0;
                    foreach (var p in items)
                    {
                        p.X += add;
                        if (p.Tok.Kind == TokKind.Space) add += per * p.Tok.Text.Length;
                    }
                }
            }
            if (shift > 0)
                foreach (var p in items) p.X += shift;

            lines.Add(MakeLine(items, lp, pageBreak));
            first = false;

            if (forced && i >= tokens.Count) emptyAfterBreak = true; // a trailing break leaves an empty line
        }

        return lines;
    }

    private static Token MakeTab(List<Token> tokens, int index, double x, double endX, bool firstLine, LineParams lp)
    {
        var t = tokens[index];

        // Candidate stops: explicit tab stops, then the hanging-indent position on the first line.
        TabStop? stop = null;
        foreach (var ts in lp.Tabs)
            if (ts.Pos > x + 0.01 && (stop == null || ts.Pos < stop.Pos)) stop = ts;

        if (lp.IndF < 0 && firstLine && lp.IndL > x + 0.01 && (stop == null || lp.IndL < stop.Pos))
            stop = new TabStop(lp.IndL, "left", "none");

        if (stop == null)
        {
            double basePos = x;
            foreach (var ts in lp.Tabs) basePos = Math.Max(basePos, ts.Pos);
            double pos = (Math.Floor(basePos / lp.DefaultTab) + 1) * lp.DefaultTab;
            stop = new TabStop(pos, "left", "none");
        }

        double stopPos = Math.Min(stop.Pos, endX);
        double width;
        if (stop.Align is "right" or "center")
        {
            double seg = 0;
            for (int k = index + 1; k < tokens.Count; k++)
            {
                var n = tokens[k];
                if (n.Kind is TokKind.Tab or TokKind.Break or TokKind.PageBreak) break;
                seg += n.Width;
            }
            width = stop.Align == "right" ? stopPos - x - seg : stopPos - x - seg / 2;
        }
        else
        {
            width = stopPos - x;
        }
        width = Math.Max(0, width);

        string? leader = stop.Leader switch
        {
            "dot" => ".",
            "hyphen" => "-",
            "underscore" => "_",
            "middleDot" => "·",
            _ => null
        };

        return new Token { Kind = TokKind.Tab, Style = t.Style, Width = width, Leader = leader };
    }

    private static LineBox MakeLine(List<Placed> items, LineParams lp, bool pageBreak)
    {
        // Ascent/descent use each run's Word font metrics, so a single line matches Word's height.
        double textAsc = 0, textDesc = 0, maxImg = 0;
        foreach (var p in items)
        {
            if (p.Tok.Kind == TokKind.Image) maxImg = Math.Max(maxImg, p.Tok.ImgH);
            else if (p.Tok.Style is { } s)
            {
                textAsc = Math.Max(textAsc, s.Size * s.Ascent);
                textDesc = Math.Max(textDesc, s.Size * s.Descent);
            }
        }

        if (textAsc == 0 && maxImg == 0) textAsc = lp.MarkSize * lp.MarkAscent;
        if (textDesc == 0) textDesc = lp.MarkSize * lp.MarkDescent;

        double asc = Math.Max(textAsc, maxImg);
        double desc = textDesc;
        double natural = asc + desc;

        double height, baseline;
        switch (lp.LineRule)
        {
            case "exact":
                height = Math.Max(1, lp.LineVal / 20.0);
                baseline = (height - natural) / 2 + asc;
                break;
            case "atLeast":
                height = Math.Max(natural, lp.LineVal / 20.0);
                baseline = asc + (height - natural);
                break;
            default:
                height = natural * (lp.LineVal / 240.0);
                baseline = asc + (height - natural);
                break;
        }

        return new LineBox { Items = items, Height = height, Baseline = baseline, PageBreakAfter = pageBreak };
    }

    // ---------------------------------------------------------------------- tables

    private static IEnumerable<XElement> TableRows(XElement tbl) => Unwrap(tbl, "tr");

    private static IEnumerable<XElement> RowCells(XElement tr) => Unwrap(tr, "tc");

    /// <summary>
    /// Child elements named <paramref name="localName"/>, looking through any depth of content
    /// controls (w:sdt/w:sdtContent) and custom XML wrappers. Repeating sections nest rows two
    /// levels deep: section sdt → item sdt → w:tr.
    /// </summary>
    private static IEnumerable<XElement> Unwrap(XElement parent, string localName)
    {
        foreach (var e in parent.Elements())
        {
            if (e.Name == W.w + localName) yield return e;
            else if (e.Name == W.w + "sdt")
            {
                var content = e.Child("sdtContent");
                if (content != null)
                    foreach (var x in Unwrap(content, localName)) yield return x;
            }
            else if (e.Name == W.w + "customXml")
                foreach (var x in Unwrap(e, localName)) yield return x;
        }
    }

    private static BorderVal? Get(Dictionary<string, BorderVal> d, string key) => d.TryGetValue(key, out var v) ? v : null;

    public static TableItem BuildTable(LayoutEnv env, XElement tbl, double width)
    {
        var styles = env.Doc.Styles;
        var tblPr = tbl.Child("tblPr");
        var ts = styles.ResolveTable(tblPr.Child("tblStyle").Attr("val"));

        var tblBorders = new Dictionary<string, BorderVal>(ts.Borders);
        foreach (var kv in DocxStyleSheet.ParseBorders(tblPr.Child("tblBorders"))) tblBorders[kv.Key] = kv.Value;

        var mar = tblPr.Child("tblCellMar");
        double defML = mar.Child("left").TwipsAttr("w") ?? mar.Child("start").TwipsAttr("w") ?? ts.MarginLeft ?? 5.4;
        double defMR = mar.Child("right").TwipsAttr("w") ?? mar.Child("end").TwipsAttr("w") ?? ts.MarginRight ?? 5.4;
        double defMT = mar.Child("top").TwipsAttr("w") ?? ts.MarginTop ?? 0;
        double defMB = mar.Child("bottom").TwipsAttr("w") ?? ts.MarginBottom ?? 0;

        var rowEls = TableRows(tbl).ToList();

        // Column grid.
        var cols = new List<double>();
        var grid = tbl.Child("tblGrid");
        if (grid != null)
            foreach (var gc in grid.Elements(W.w + "gridCol"))
                cols.Add(gc.TwipsAttr("w") ?? 0);

        if (cols.Count == 0 && rowEls.Count > 0)
        {
            foreach (var tc in RowCells(rowEls[0]))
            {
                var tcPr0 = tc.Child("tcPr");
                int span = (int)(W.Num(tcPr0.Child("gridSpan").Attr("val")) ?? 1);
                double w0 = tcPr0.Child("tcW").TwipsAttr("w") ?? 72;
                for (int s = 0; s < Math.Max(1, span); s++) cols.Add(w0 / Math.Max(1, span));
            }
        }
        if (cols.Count == 0) cols.Add(width);

        double total = cols.Sum();
        var tblW = tblPr.Child("tblW");
        if (tblW != null && tblW.Attr("type") == "pct" && W.Num(tblW.Attr("w")) is double pct && pct > 0 && total > 0)
        {
            double target = pct / 5000.0 * width;
            double k = target / total;
            for (int c = 0; c < cols.Count; c++) cols[c] *= k;
            total = cols.Sum();
        }
        double indent = tblPr.Child("tblInd").TwipsAttr("w") ?? 0;
        if (total + Math.Max(0, indent) > width + 1 && total > 0)
        {
            double k = Math.Max(10, width - Math.Max(0, indent)) / total;
            for (int c = 0; c < cols.Count; c++) cols[c] *= k;
            total = cols.Sum();
        }

        var colX = new double[cols.Count + 1];
        for (int c = 0; c < cols.Count; c++) colX[c + 1] = colX[c] + cols[c];

        var rows = new List<RowBox>();
        var rowMinHeights = new List<(double Val, bool Exact)>();

        foreach (var tr in rowEls)
        {
            var trPr = tr.Child("trPr");
            var row = new RowBox { IsHeader = trPr.Child("tblHeader") != null };
            var th = trPr.Child("trHeight");
            double hVal = th.TwipsAttr("val") ?? 0;
            rowMinHeights.Add((hVal, th.Attr("hRule") == "exact"));

            int colIndex = (int)(W.Num(trPr.Child("gridBefore").Attr("val")) ?? 0);

            foreach (var tc in RowCells(tr))
            {
                var tcPr = tc.Child("tcPr");
                int span = Math.Max(1, (int)(W.Num(tcPr.Child("gridSpan").Attr("val")) ?? 1));
                if (colIndex >= cols.Count) break;
                int endCol = Math.Min(cols.Count, colIndex + span);

                var cell = new CellBox
                {
                    ColStart = colIndex,
                    ColSpan = endCol - colIndex,
                    X = colX[colIndex],
                    Width = colX[endCol] - colX[colIndex]
                };

                var vm = tcPr.Child("vMerge");
                if (vm != null && vm.Attr("val") != "restart") cell.IsMergeContinuation = true;

                var cm = tcPr.Child("tcMar");
                cell.MarginL = cm.Child("left").TwipsAttr("w") ?? cm.Child("start").TwipsAttr("w") ?? defML;
                cell.MarginR = cm.Child("right").TwipsAttr("w") ?? cm.Child("end").TwipsAttr("w") ?? defMR;
                cell.MarginT = cm.Child("top").TwipsAttr("w") ?? defMT;
                cell.MarginB = cm.Child("bottom").TwipsAttr("w") ?? defMB;

                string? fill = tcPr.Child("shd").Attr("fill");
                if (fill != null && fill.Length == 6 && !fill.Equals("auto", StringComparison.OrdinalIgnoreCase))
                    cell.Fill = fill.ToUpperInvariant();

                cell.VAlign = tcPr.Child("vAlign").Attr("val") ?? "top";

                foreach (var kv in DocxStyleSheet.ParseBorders(tcPr.Child("tcBorders")))
                    cell.Borders[kv.Key] = kv.Value;

                if (!cell.IsMergeContinuation)
                {
                    double inner = Math.Max(5, cell.Width - cell.MarginL - cell.MarginR);
                    // Cell paragraphs pick up the table style's pPr/rPr (restored for nested tables).
                    string? outerTableStyle = env.TableStyleId;
                    env.TableStyleId = styles.EffectiveTableStyle(tblPr.Child("tblStyle").Attr("val"));
                    try
                    {
                        cell.Items = BuildBlocks(env, tc.Elements().Where(x => x.Name != W.w + "tcPr"), inner);
                    }
                    finally
                    {
                        env.TableStyleId = outerTableStyle;
                    }
                    cell.ContentHeight = cell.Items.Sum(it => it.Height);
                }

                row.Cells.Add(cell);
                colIndex = endCol;
            }
            rows.Add(row);
        }

        // Vertical merges: a cell spans the following rows that continue it in the same column.
        for (int r = 0; r < rows.Count; r++)
            foreach (var cell in rows[r].Cells.Where(c => !c.IsMergeContinuation))
            {
                int span = 1;
                for (int k = r + 1; k < rows.Count; k++)
                {
                    bool continues = rows[k].Cells.Any(c => c.IsMergeContinuation && c.ColStart == cell.ColStart);
                    if (!continues) break;
                    span++;
                }
                cell.RowSpan = span;
            }

        // Borders: explicit cell borders win; otherwise the table's outer/inner borders apply.
        for (int r = 0; r < rows.Count; r++)
            foreach (var cell in rows[r].Cells)
            {
                int lastRow = r + cell.RowSpan - 1;
                bool leftEdge = cell.ColStart == 0;
                bool rightEdge = cell.ColStart + cell.ColSpan >= cols.Count;
                bool topEdge = r == 0;
                bool bottomEdge = lastRow >= rows.Count - 1;

                if (!cell.Borders.ContainsKey("left"))
                    cell.Borders["left"] = Get(tblBorders, leftEdge ? "left" : "insideV");
                if (!cell.Borders.ContainsKey("right"))
                    cell.Borders["right"] = Get(tblBorders, rightEdge ? "right" : "insideV");
                if (!cell.Borders.ContainsKey("top"))
                    cell.Borders["top"] = Get(tblBorders, topEdge ? "top" : "insideH");
                if (!cell.Borders.ContainsKey("bottom"))
                    cell.Borders["bottom"] = Get(tblBorders, bottomEdge ? "bottom" : "insideH");

                // Word counts horizontal border widths in the row height (collapsed borders: each
                // row owns its top border, the last row also its bottom one). Folding them into the
                // cell margins grows the row and moves the text clear of the line, as Word does.
                if (cell.Borders.GetValueOrDefault("top") is { None: false } top) cell.MarginT += top.Width;
                if (bottomEdge && cell.Borders.GetValueOrDefault("bottom") is { None: false } bottom)
                    cell.MarginB += bottom.Width;
            }

        // Row heights.
        for (int r = 0; r < rows.Count; r++)
        {
            double h = 0;
            foreach (var cell in rows[r].Cells)
                if (!cell.IsMergeContinuation && cell.RowSpan == 1)
                    h = Math.Max(h, cell.ContentHeight + cell.MarginT + cell.MarginB);

            var (val, exact) = rowMinHeights[r];
            h = exact && val > 0 ? val : Math.Max(h, val);
            if (h <= 0) h = 12;
            rows[r].Height = h;
        }

        // Merged cells may need more room than the rows they cover provide.
        for (int r = 0; r < rows.Count; r++)
            foreach (var cell in rows[r].Cells.Where(c => !c.IsMergeContinuation && c.RowSpan > 1))
            {
                double have = 0;
                for (int k = r; k < r + cell.RowSpan; k++) have += rows[k].Height;
                double need = cell.ContentHeight + cell.MarginT + cell.MarginB;
                if (need > have) rows[r + cell.RowSpan - 1].Height += need - have;
            }

        // Group rows that must stay together because of vertical merges.
        var table = new TableItem();
        string? jc = tblPr.Child("jc").Attr("val");
        table.Left = jc switch
        {
            "center" => Math.Max(0, (width - total) / 2),
            "right" or "end" => Math.Max(0, width - total),
            _ => Math.Max(0, indent)
        };

        int idx = 0;
        while (idx < rows.Count)
        {
            int groupEnd = idx;
            var g = new RowGroup();
            for (int r = idx; r <= groupEnd && r < rows.Count; r++)
            {
                g.Rows.Add(rows[r]);
                foreach (var cell in rows[r].Cells)
                    if (!cell.IsMergeContinuation) groupEnd = Math.Max(groupEnd, r + cell.RowSpan - 1);
            }
            table.Groups.Add(g);
            idx = groupEnd + 1;
        }

        return table;
    }
}
