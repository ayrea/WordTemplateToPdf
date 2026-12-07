namespace WordToPdf.Pdf;

internal enum TokKind { Text, Space, Tab, Break, PageBreak, Image }

/// <summary>An indivisible piece of inline content: a word fragment, a space, a tab, a break or a picture.</summary>
internal sealed class Token
{
    public TokKind Kind;
    public string Text = "";
    public TextStyle? Style;
    public double Width;
    public bool BreakAfter;          // a line may wrap after this token (e.g. after a hyphen)
    public PdfImage? Image;
    public double ImgW, ImgH;
    public string? Leader;           // leader character for a tab ('.', '-', '_')

    public static Token MakeText(string text, TextStyle st, bool breakAfter = false) => new()
    {
        Kind = TokKind.Text, Text = text, Style = st, Width = st.Measure(text), BreakAfter = breakAfter
    };

    public static Token MakeSpace(int count, TextStyle st) => new()
    {
        Kind = TokKind.Space, Text = new string(' ', count), Style = st, Width = st.Measure(new string(' ', count))
    };
}

internal sealed class Placed
{
    public Token Tok;
    public double X;                 // offset from the left edge of the containing box
    public Placed(Token tok, double x) { Tok = tok; X = x; }
}

internal sealed class LineBox
{
    public List<Placed> Items = new();
    public double Height;
    public double Baseline;          // distance from the top of the line to the text baseline
    public bool PageBreakAfter;
}

internal abstract class FlowItem
{
    public abstract double Height { get; }
    public bool KeepNext;

    /// <summary>Draws the whole item with its top-left at (x, top).</summary>
    public abstract void DrawAll(PageCanvas c, double x, double top);
}

internal sealed class ParaItem : FlowItem
{
    public List<LineBox> Lines = new();
    public double Before, After;
    public bool KeepLines, PageBreakBefore, Contextual;
    public string? StyleId;
    public double Width;                         // width of the containing box
    public double BoxLeft, BoxRight;             // paragraph box (after indents) for fills and borders
    public string? Fill;
    public Dictionary<string, BorderVal>? Borders;

    public double LinesHeight => Lines.Sum(l => l.Height);
    public override double Height => Before + LinesHeight + After;

    /// <summary>Draws lines [from, from+count) with the first of them at <paramref name="top"/>.</summary>
    public void DrawLines(PageCanvas c, double x, double top, int from, int count)
    {
        double y = top;
        double blockTop = top;
        for (int i = from; i < from + count && i < Lines.Count; i++)
        {
            var line = Lines[i];

            if (Fill != null)
                c.FillRect(x + BoxLeft, y, BoxRight - BoxLeft, line.Height, Fill);

            foreach (var p in line.Items)
                DrawToken(c, x + p.X, y + line.Baseline, y, line.Height, p.Tok);

            y += line.Height;
        }

        if (Borders != null)
            DrawBorders(c, x, blockTop, y, from == 0, from + count >= Lines.Count);
    }

    private static void DrawToken(PageCanvas c, double x, double baseline, double lineTop, double lineHeight, Token t)
    {
        switch (t.Kind)
        {
            case TokKind.Text:
            case TokKind.Space:
                if (t.Style == null) return;
                if (t.Style.Highlight != null)
                    c.FillRect(x, baseline - t.Style.Size * 0.93, t.Width, t.Style.Size * 1.15, t.Style.Highlight);
                c.Text(x, baseline, t.Text, t.Style);
                break;

            case TokKind.Tab:
                if (t.Style == null) return;
                if (!string.IsNullOrEmpty(t.Leader) && t.Width > 0)
                {
                    double cw = t.Style.Measure(t.Leader);
                    if (cw > 0)
                    {
                        int n = (int)Math.Floor(t.Width / cw);
                        if (n > 0)
                        {
                            string s = new string(t.Leader[0], n);
                            c.Text(x + t.Width - cw * n, baseline, s, t.Style with { Underline = false, Strike = false, Highlight = null });
                        }
                    }
                }
                break;

            case TokKind.Image:
                if (t.Image != null)
                    c.Image(t.Image, x, baseline - t.ImgH, t.ImgW, t.ImgH);
                break;
        }
    }

    private void DrawBorders(PageCanvas c, double x, double top, double bottom, bool isFirst, bool isLast)
    {
        if (Borders == null) return;
        double l = x + BoxLeft, r = x + BoxRight;

        if (isFirst && Borders.TryGetValue("top", out var t) && !t.None)
            c.Line(l, top, r, top, t.Width, t.Color);
        if (isLast && Borders.TryGetValue("bottom", out var b) && !b.None)
            c.Line(l, bottom, r, bottom, b.Width, b.Color);
        if (Borders.TryGetValue("left", out var lf) && !lf.None)
            c.Line(l, top, l, bottom, lf.Width, lf.Color);
        if (Borders.TryGetValue("right", out var rt) && !rt.None)
            c.Line(r, top, r, bottom, rt.Width, rt.Color);
    }

    public override void DrawAll(PageCanvas c, double x, double top)
        => DrawLines(c, x, top + Before, 0, Lines.Count);
}

internal sealed class CellBox
{
    public int ColStart, ColSpan = 1;
    public int RowSpan = 1;           // number of rows covered when this cell starts a vertical merge
    public bool IsMergeContinuation;  // covered by a cell above; draws nothing
    public double X, Width;           // relative to the table's left edge
    public double MarginL, MarginR, MarginT, MarginB;
    public string? Fill;
    public string VAlign = "top";
    public Dictionary<string, BorderVal?> Borders = new();
    public List<FlowItem> Items = new();
    public double ContentHeight;
}

internal sealed class RowBox
{
    public List<CellBox> Cells = new();
    public double Height;
    public bool IsHeader;
}

/// <summary>Rows that must stay together on a page (a single row, or rows joined by vertical merges).</summary>
internal sealed class RowGroup
{
    public List<RowBox> Rows = new();
    public double Height => Rows.Sum(r => r.Height);
    public bool IsHeader => Rows.All(r => r.IsHeader);
}

internal sealed class TableItem : FlowItem
{
    public List<RowGroup> Groups = new();
    public double Left;               // offset of the table's left edge inside the containing box
    public override double Height => Groups.Sum(g => g.Height);

    public void DrawGroup(PageCanvas c, double x, double top, RowGroup g)
    {
        double y = top;
        for (int ri = 0; ri < g.Rows.Count; ri++)
        {
            var row = g.Rows[ri];
            foreach (var cell in row.Cells)
            {
                if (cell.IsMergeContinuation) continue;

                double h = row.Height;
                for (int k = 1; k < cell.RowSpan && ri + k < g.Rows.Count; k++) h += g.Rows[ri + k].Height;
                DrawCell(c, x + Left + cell.X, y, cell.Width, h, cell);
            }
            y += row.Height;
        }
    }

    private static void DrawCell(PageCanvas c, double x, double y, double w, double h, CellBox cell)
    {
        if (cell.Fill != null) c.FillRect(x, y, w, h, cell.Fill);

        // Content, positioned according to the cell's vertical alignment.
        double inner = h - cell.MarginT - cell.MarginB;
        double offset = cell.VAlign switch
        {
            "center" => Math.Max(0, (inner - cell.ContentHeight) / 2),
            "bottom" => Math.Max(0, inner - cell.ContentHeight),
            _ => 0
        };
        double cy = y + cell.MarginT + offset;
        foreach (var item in cell.Items)
        {
            item.DrawAll(c, x + cell.MarginL, cy);
            cy += item.Height;
        }

        foreach (var kv in cell.Borders)
        {
            var b = kv.Value;
            if (b == null || b.None) continue;
            switch (kv.Key)
            {
                case "top": c.Line(x, y, x + w, y, b.Width, b.Color); break;
                case "bottom": c.Line(x, y + h, x + w, y + h, b.Width, b.Color); break;
                case "left": c.Line(x, y, x, y + h, b.Width, b.Color); break;
                case "right": c.Line(x + w, y, x + w, y + h, b.Width, b.Color); break;
            }
        }
    }

    public override void DrawAll(PageCanvas c, double x, double top)
    {
        double y = top;
        foreach (var g in Groups)
        {
            DrawGroup(c, x, y, g);
            y += g.Height;
        }
    }
}
