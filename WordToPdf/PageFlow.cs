using System.Xml.Linq;

namespace WordToPdf.Pdf;

/// <summary>Page geometry and header/footer references of one Word section (w:sectPr).</summary>
internal sealed class PageSetup
{
    public double PageW = 595.3, PageH = 841.9;           // A4 in points, used when the file has no w:pgSz
    public double MT = 72, MR = 72, MB = 72, ML = 72;
    public double HeaderDist = 36, FooterDist = 36;
    public string? HdrDefault, HdrFirst, FtrDefault, FtrFirst;
    public bool TitlePg, Continuous;

    public double BodyWidth => Math.Max(36, PageW - ML - MR);

    public PageSetup Clone() => (PageSetup)MemberwiseClone();

    /// <summary>Reads a section's settings; header/footer references not stated are inherited from the previous section.</summary>
    public static PageSetup Parse(XElement? sectPr, PageSetup? prev)
    {
        var s = prev?.Clone() ?? new PageSetup();
        s.TitlePg = false;
        s.Continuous = false;
        if (sectPr == null) return s;

        var sz = sectPr.Child("pgSz");
        var pw = sz.TwipsAttr("w");
        var ph = sz.TwipsAttr("h");
        if (pw is > 0) s.PageW = pw.Value;
        if (ph is > 0) s.PageH = ph.Value;

        var mar = sectPr.Child("pgMar");
        if (mar != null)
        {
            s.MT = Math.Abs(mar.TwipsAttr("top") ?? s.MT);
            s.MB = Math.Abs(mar.TwipsAttr("bottom") ?? s.MB);
            s.ML = Math.Abs(mar.TwipsAttr("left") ?? s.ML);
            s.MR = Math.Abs(mar.TwipsAttr("right") ?? s.MR);
            s.HeaderDist = Math.Abs(mar.TwipsAttr("header") ?? s.HeaderDist);
            s.FooterDist = Math.Abs(mar.TwipsAttr("footer") ?? s.FooterDist);
        }

        s.Continuous = sectPr.Child("type").Attr("val") == "continuous";
        s.TitlePg = sectPr.Child("titlePg").OnOff() == true;

        foreach (var h in sectPr.Elements(W.w + "headerReference"))
        {
            string? id = (string?)h.Attribute(W.r + "id");
            string type = h.Attr("type") ?? "default";
            if (type == "default") s.HdrDefault = id;
            else if (type == "first") s.HdrFirst = id;
        }
        foreach (var f in sectPr.Elements(W.w + "footerReference"))
        {
            string? id = (string?)f.Attribute(W.r + "id");
            string type = f.Attr("type") ?? "default";
            if (type == "default") s.FtrDefault = id;
            else if (type == "first") s.FtrFirst = id;
        }
        return s;
    }
}

internal sealed class PageRec
{
    public PageSetup S = new();
    public bool IsFirst;                       // first page of its section (selects the "first page" header/footer)
    public double Top, Bottom;                 // body area, top-down coordinates
    public List<Action<PageCanvas>> Ops = new();
}

/// <summary>Places block items (paragraphs and tables) onto pages, splitting where needed.</summary>
internal sealed class PageFlow
{
    private readonly DocContext _ctx;
    private readonly Dictionary<string, PackageRel> _mainRels;
    private readonly Dictionary<(PageSetup, bool), (double Top, double Bottom)> _limits = new();

    private PageRec? _cur;
    private double _y;
    private bool _needNew = true;
    private bool _firstInSection;
    private PageSetup _setup = new();

    public List<PageRec> Pages { get; } = new();

    public PageFlow(DocContext ctx, Dictionary<string, PackageRel> mainRels)
    {
        _ctx = ctx;
        _mainRels = mainRels;
    }

    // ------------------------------------------------------ header and footer

    public string? HeaderRef(PageSetup s, bool first) => first && s.TitlePg ? s.HdrFirst : s.HdrDefault;
    public string? FooterRef(PageSetup s, bool first) => first && s.TitlePg ? s.FtrFirst : s.FtrDefault;

    public List<FlowItem> BuildPart(string? relId, PageSetup s, int pageNo, int total)
    {
        if (relId == null || !_mainRels.TryGetValue(relId, out var rel) || rel.External) return new List<FlowItem>();
        var doc = _ctx.Pkg.LoadXml(rel.Target);
        if (doc?.Root == null) return new List<FlowItem>();

        var env = new LayoutEnv(_ctx, _ctx.Pkg.LoadRels(rel.Target)) { PageNumber = pageNo, TotalPages = total };
        return Layouter.BuildBlocks(env, doc.Root.Elements(), s.BodyWidth);
    }

    private (double Top, double Bottom) Limits(PageSetup s, bool first)
    {
        if (_limits.TryGetValue((s, first), out var cached)) return cached;

        double h = BuildPart(HeaderRef(s, first), s, 1, 1).Sum(i => i.Height);
        double f = BuildPart(FooterRef(s, first), s, 1, 1).Sum(i => i.Height);

        double top = s.MT;
        if (h > 0) top = Math.Max(top, s.HeaderDist + h);
        double bottom = s.PageH - s.MB;
        if (f > 0) bottom = Math.Min(bottom, s.PageH - s.FooterDist - f);

        if (bottom - top < 36) { top = s.MT; bottom = s.PageH - s.MB; } // header/footer too tall: ignore them

        var r = (top, bottom);
        _limits[(s, first)] = r;
        return r;
    }

    // ----------------------------------------------------------------- flow

    private void Start()
    {
        var (top, bottom) = Limits(_setup, _firstInSection);
        _cur = new PageRec { S = _setup, IsFirst = _firstInSection, Top = top, Bottom = bottom };
        Pages.Add(_cur);
        _y = top;
        _needNew = false;
        _firstInSection = false;
    }

    public void AddSection(PageSetup s, List<FlowItem> items)
    {
        _setup = s;
        if (!s.Continuous || _cur == null)
        {
            _needNew = true;
            _firstInSection = true;
        }

        for (int i = 0; i < items.Count; i++)
        {
            double next = i + 1 < items.Count ? FirstChunk(items[i + 1]) : 0;
            switch (items[i])
            {
                case ParaItem p: AddPara(p, next); break;
                case TableItem t: AddTable(t); break;
            }
        }
    }

    public void EnsureOnePage()
    {
        if (Pages.Count == 0) Start();
    }

    private static double FirstChunk(FlowItem it) => it switch
    {
        ParaItem p => p.Before + (p.Lines.Count > 0 ? p.Lines[0].Height : 0),
        TableItem t => t.Groups.Count > 0 ? t.Groups[0].Height : 0,
        _ => 0
    };

    private void AddPara(ParaItem p, double nextChunk)
    {
        double x = _setup.ML;
        if (p.PageBreakBefore && _cur != null && _y > _cur.Top + 0.01) _needNew = true;

        int idx = 0;
        while (true)
        {
            if (_needNew || _cur == null) Start();
            var page = _cur!;

            bool atTop = _y <= page.Top + 0.01;
            double before = idx == 0 && (!atTop || page.IsFirst) ? p.Before : 0;
            double avail = page.Bottom - _y - before;

            int remaining = p.Lines.Count - idx;
            int n = 0;
            double h = 0;
            while (idx + n < p.Lines.Count && h + p.Lines[idx + n].Height <= avail + 0.01)
            {
                h += p.Lines[idx + n].Height;
                n++;
            }

            if (idx == 0 && n < remaining && p.KeepLines && !atTop)
            {
                n = 0;
            }
            else if (idx == 0 && n == remaining && p.KeepNext && !atTop && nextChunk > avail - h)
            {
                n = 0;
            }
            else if (n < remaining)
            {
                // Widow and orphan control: never leave a single line alone on either page.
                if (idx == 0 && n == 1 && remaining >= 2 && !atTop) n = 0;
                else if (remaining - n == 1 && n >= 2) n--;
            }

            if (n == 0)
            {
                if (!atTop) { _needNew = true; continue; }
                n = 1; // not even one line fits on an empty page: place it anyway
            }

            h = 0;
            for (int k = 0; k < n; k++) h += p.Lines[idx + k].Height;

            double yy = _y + before;
            int ii = idx, nn = n;
            var pp = p;
            page.Ops.Add(c => pp.DrawLines(c, x, yy, ii, nn));

            _y = yy + h;
            idx += n;

            bool pageBreak = p.Lines[idx - 1].PageBreakAfter;
            if (idx >= p.Lines.Count)
            {
                _y += p.After;
                if (pageBreak) _needNew = true;
                break;
            }
            _needNew = true;
        }
    }

    private void AddTable(TableItem t)
    {
        double x = _setup.ML;
        int headerCount = t.Groups.TakeWhile(g => g.IsHeader).Count();

        for (int gi = 0; gi < t.Groups.Count; gi++)
        {
            var g = t.Groups[gi];

            if (!_needNew && _cur != null && g.Height > _cur.Bottom - _y + 0.01 && _y > _cur.Top + 0.01)
                _needNew = true;

            if (_needNew || _cur == null)
            {
                Start();
                // Repeat header rows at the top of each continuation page.
                if (gi >= headerCount && headerCount > 0)
                    for (int hi = 0; hi < headerCount; hi++)
                    {
                        var hg = t.Groups[hi];
                        double hy = _y;
                        _cur!.Ops.Add(c => t.DrawGroup(c, x, hy, hg));
                        _y += hg.Height;
                    }
            }

            double yy = _y;
            var gg = g;
            _cur!.Ops.Add(c => t.DrawGroup(c, x, yy, gg));
            _y += g.Height;
        }
    }
}
