using System.Globalization;
using System.Text;

namespace WordToPdf.Pdf;

/// <summary>Resolved character formatting used for measuring and drawing text.</summary>
internal sealed record TextStyle(
    FontFamilyKind Kind, bool Bold, bool Italic, bool Underline, bool Strike,
    double Size, string? Color, string? Highlight, int Rise,
    double Ascent = 0.93, double Descent = 0.22) // line metrics of the Word font, as fractions of Size
{
    /// <summary>Superscript and subscript text is drawn at a reduced size.</summary>
    public double EffectiveSize => Rise != 0 ? Size * 0.65 : Size;

    public double Measure(string text)
    {
        double w = 0;
        foreach (char c in text) w += PdfFonts.Width(Kind, Bold, Italic, c);
        return w * EffectiveSize / 1000.0;
    }
}

/// <summary>Fonts and images used by the document; written once into a shared /Resources dictionary.</summary>
internal sealed class PdfResources
{
    private readonly Dictionary<string, string> _fonts = new();
    private readonly Dictionary<PdfImage, string> _images = new(ReferenceEqualityComparer.Instance);

    public IReadOnlyDictionary<string, string> Fonts => _fonts;
    public IReadOnlyDictionary<PdfImage, string> Images => _images;

    public string FontName(FontFamilyKind kind, bool bold, bool italic)
    {
        string baseFont = PdfFonts.BaseFont(kind, bold, italic);
        if (!_fonts.TryGetValue(baseFont, out var name))
        {
            name = "F" + (_fonts.Count + 1).ToString(CultureInfo.InvariantCulture);
            _fonts[baseFont] = name;
        }
        return name;
    }

    public string ImageName(PdfImage img)
    {
        if (!_images.TryGetValue(img, out var name))
        {
            name = "Im" + (_images.Count + 1).ToString(CultureInfo.InvariantCulture);
            _images[img] = name;
        }
        return name;
    }
}

/// <summary>
/// Builds the content stream (ISO 32000-1, chapter 8 and 9 operators) of one page.
/// Public coordinates are in points measured from the top-left corner of the page, as in a layout engine;
/// they are converted to PDF user space (origin bottom-left) here.
/// </summary>
internal sealed class PageCanvas
{
    private readonly StringBuilder _sb = new();
    private readonly PdfResources _res;

    public double Width { get; }
    public double Height { get; }

    public PageCanvas(double width, double height, PdfResources res)
    {
        Width = width;
        Height = height;
        _res = res;
    }

    private static string N(double v) => PdfWriter.N(v);

    private static string Rgb(string? hex)
    {
        if (hex == null || hex.Length != 6) return "0 0 0";
        int r = Convert.ToInt32(hex.Substring(0, 2), 16);
        int g = Convert.ToInt32(hex.Substring(2, 2), 16);
        int b = Convert.ToInt32(hex.Substring(4, 2), 16);
        return $"{N(r / 255.0)} {N(g / 255.0)} {N(b / 255.0)}";
    }

    public void FillRect(double x, double top, double w, double h, string hex)
    {
        if (w <= 0 || h <= 0) return;
        _sb.Append($"{Rgb(hex)} rg {N(x)} {N(Height - top - h)} {N(w)} {N(h)} re f\n");
    }

    public void Line(double x1, double y1, double x2, double y2, double width, string? hex)
    {
        _sb.Append($"{Rgb(hex)} RG {N(width)} w {N(x1)} {N(Height - y1)} m {N(x2)} {N(Height - y2)} l S\n");
    }

    /// <summary>Draws one run of text with its baseline at <paramref name="baseline"/> (top-down coordinates).</summary>
    public void Text(double x, double baseline, string text, TextStyle st)
    {
        if (text.Length == 0) return;

        double size = st.EffectiveSize;
        double y = baseline - (st.Rise > 0 ? st.Size * 0.35 : st.Rise < 0 ? -st.Size * 0.12 : 0);
        string font = _res.FontName(st.Kind, st.Bold, st.Italic);

        if (!string.IsNullOrWhiteSpace(text))
        {
            _sb.Append($"BT {Rgb(st.Color)} rg /{font} {N(size)} Tf 1 0 0 1 {N(x)} {N(Height - y)} Tm {PdfFonts.LiteralString(text)} Tj ET\n");
        }

        double width = st.Measure(text);
        if (st.Underline)
            Line(x, y + size * 0.12, x + width, y + size * 0.12, Math.Max(0.4, size * 0.05), st.Color);
        if (st.Strike)
            Line(x, y - size * 0.28, x + width, y - size * 0.28, Math.Max(0.4, size * 0.05), st.Color);
    }

    public void Image(PdfImage img, double x, double top, double w, double h)
    {
        string name = _res.ImageName(img);
        _sb.Append($"q {N(w)} 0 0 {N(h)} {N(x)} {N(Height - top - h)} cm /{name} Do Q\n");
    }

    public byte[] ToBytes() => Encoding.Latin1.GetBytes(_sb.ToString());
}
