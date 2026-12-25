using System.Globalization;
using System.Text;

namespace WordToPdf.Pdf;

internal enum FontFamilyKind { Sans, Serif, Mono }

/// <summary>
/// The standard 14 PDF fonts (ISO 32000-1, 9.6.2.2) with their Adobe core AFM glyph widths for
/// ASCII 32..126. Text is encoded with WinAnsiEncoding. These fonts need no embedding.
/// </summary>
internal static class PdfFonts
{
    private static readonly int[] Helv =
    {
        278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
        556,556,556,556,556,556,556,556,556,556,
        278,278,584,584,584,556,1015,
        667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,
        278,278,278,469,556,333,
        556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,
        334,260,334,584
    };

    private static readonly int[] HelvBold =
    {
        278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,
        556,556,556,556,556,556,556,556,556,556,
        333,333,584,584,584,611,975,
        722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,722,667,611,722,667,944,667,667,611,
        333,278,333,584,556,333,
        556,611,556,611,556,333,611,611,278,278,556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,
        389,280,389,584
    };

    private static readonly int[] Times =
    {
        250,333,408,500,500,833,778,180,333,333,500,564,250,333,250,278,
        500,500,500,500,500,500,500,500,500,500,
        278,278,564,564,564,444,921,
        722,667,667,722,611,556,722,722,333,389,722,611,889,722,722,556,722,667,556,611,722,722,944,722,722,611,
        333,278,333,469,500,333,
        444,500,444,500,444,333,500,500,278,278,500,278,778,500,500,500,500,333,389,278,500,500,722,500,500,444,
        480,200,480,541
    };

    private static readonly int[] TimesBold =
    {
        250,333,555,500,500,1000,833,278,333,333,500,570,250,333,250,278,
        500,500,500,500,500,500,500,500,500,500,
        333,333,570,570,570,500,930,
        722,667,722,722,667,611,778,778,389,500,778,667,944,722,778,611,778,722,556,667,722,722,1000,722,722,667,
        333,278,333,581,500,333,
        500,556,444,556,444,333,500,556,278,333,556,278,833,556,500,556,556,444,389,333,556,500,722,500,500,444,
        394,220,394,520
    };

    private static readonly int[] TimesItalic =
    {
        250,333,420,500,500,833,778,214,333,333,500,675,250,333,250,278,
        500,500,500,500,500,500,500,500,500,500,
        333,333,675,675,675,500,920,
        611,611,667,722,611,611,722,722,333,444,667,556,833,667,722,611,722,611,500,556,722,611,833,611,556,556,
        389,278,389,422,500,333,
        500,500,444,500,444,278,500,500,278,278,444,278,722,500,500,500,500,389,389,278,500,444,667,444,444,389,
        400,275,400,541
    };

    private static readonly int[] TimesBoldItalic =
    {
        250,389,555,500,500,833,778,278,333,333,500,570,250,333,250,278,
        500,500,500,500,500,500,500,500,500,500,
        333,333,570,570,570,500,832,
        667,667,667,722,667,667,722,778,389,500,667,611,889,722,722,611,722,667,556,611,722,667,889,667,611,611,
        333,278,333,570,500,333,
        500,500,444,500,444,333,500,556,278,278,500,278,778,556,500,500,500,389,389,278,556,444,667,500,444,389,
        348,220,348,570
    };

    /// <summary>The PDF BaseFont name for a family and style.</summary>
    public static string BaseFont(FontFamilyKind kind, bool bold, bool italic) => kind switch
    {
        FontFamilyKind.Serif => (bold, italic) switch
        {
            (false, false) => "Times-Roman",
            (true, false) => "Times-Bold",
            (false, true) => "Times-Italic",
            _ => "Times-BoldItalic"
        },
        FontFamilyKind.Mono => (bold, italic) switch
        {
            (false, false) => "Courier",
            (true, false) => "Courier-Bold",
            (false, true) => "Courier-Oblique",
            _ => "Courier-BoldOblique"
        },
        _ => (bold, italic) switch
        {
            (false, false) => "Helvetica",
            (true, false) => "Helvetica-Bold",
            (false, true) => "Helvetica-Oblique",
            _ => "Helvetica-BoldOblique"
        }
    };

    /// <summary>Glyph advance width in 1/1000 em.</summary>
    public static int Width(FontFamilyKind kind, bool bold, bool italic, char c)
    {
        if (kind == FontFamilyKind.Mono) return 600;

        if (c == ' ') c = ' ';

        int[] table = kind == FontFamilyKind.Serif
            ? (bold, italic) switch
            {
                (false, false) => Times,
                (true, false) => TimesBold,
                (false, true) => TimesItalic,
                _ => TimesBoldItalic
            }
            : (bold ? HelvBold : Helv);

        if (c >= 32 && c <= 126) return table[c - 32];

        bool serif = kind == FontFamilyKind.Serif;
        switch (c)
        {
            case '•': return 350;                         // bullet
            case '–': return serif ? 500 : 556;           // en dash
            case '—': return 1000;                        // em dash
            case '‘': case '’': return serif ? 333 : (bold ? 278 : 222);
            case '“': case '”': return serif ? (italic && !bold ? 556 : (bold ? 500 : 444)) : (bold ? 500 : 333);
            case '…': return 1000;                        // ellipsis
            case '€': return serif ? 500 : 556;           // euro
            case '™': return serif ? 980 : 1000;          // trademark
            case '©': case '®': return serif ? 760 : 737;
            case '°': return 400;
            case '\t': return 0;
        }

        // Accented Latin letters: use the width of the unaccented base letter.
        string decomposed = c.ToString().Normalize(NormalizationForm.FormD);
        if (decomposed.Length > 0 && decomposed[0] >= 32 && decomposed[0] <= 126 && decomposed[0] != c)
            return table[decomposed[0] - 32];

        return table['n' - 32]; // fallback: an average-width letter
    }

    /// <summary>Maps a Unicode character to its WinAnsiEncoding (Windows-1252) code, or '?' if unavailable.</summary>
    public static byte ToWinAnsi(char c)
    {
        if (c == ' ') return 0xA0;
        if (c >= 32 && c <= 126) return (byte)c;
        if (c >= 0xA0 && c <= 0xFF) return (byte)c;
        switch (c)
        {
            case '€': return 0x80;
            case '‚': return 0x82;
            case 'ƒ': return 0x83;
            case '„': return 0x84;
            case '…': return 0x85;
            case '†': return 0x86;
            case '‡': return 0x87;
            case 'ˆ': return 0x88;
            case '‰': return 0x89;
            case 'Š': return 0x8A;
            case '‹': return 0x8B;
            case 'Œ': return 0x8C;
            case 'Ž': return 0x8E;
            case '‘': return 0x91;
            case '’': return 0x92;
            case '“': return 0x93;
            case '”': return 0x94;
            case '•': return 0x95;
            case '–': return 0x96;
            case '—': return 0x97;
            case '˜': return 0x98;
            case '™': return 0x99;
            case 'š': return 0x9A;
            case '›': return 0x9B;
            case 'œ': return 0x9C;
            case 'ž': return 0x9E;
            case 'Ÿ': return 0x9F;
            case '‐': case '‑': case '−': return (byte)'-';
            case ' ': case ' ': case ' ': case ' ': return (byte)' ';
        }

        // Try dropping diacritics (e.g. Latin Extended letters).
        string d = c.ToString().Normalize(NormalizationForm.FormD);
        if (d.Length > 0 && d[0] >= 32 && d[0] <= 126) return (byte)d[0];

        return (byte)'?';
    }

    /// <summary>Encodes text as a PDF literal string with WinAnsi bytes, e.g. "(Hello \(world\))".</summary>
    public static string LiteralString(string text)
    {
        var sb = new StringBuilder("(");
        foreach (char c in text)
        {
            byte b = ToWinAnsi(c);
            switch (b)
            {
                case (byte)'(': sb.Append("\\("); break;
                case (byte)')': sb.Append("\\)"); break;
                case (byte)'\\': sb.Append("\\\\"); break;
                default:
                    if (b < 32 || b > 126)
                        sb.Append('\\').Append(Convert.ToString(b, 8).PadLeft(3, '0'));
                    else
                        sb.Append((char)b);
                    break;
            }
        }
        sb.Append(')');
        return sb.ToString();
    }

    /// <summary>Classifies a Word font name into one of the three standard families.</summary>
    /// <summary>
    /// Ascent and descent of a Word font as fractions of the font size, taken from the font's
    /// OS/2 win metrics (plus hhea line gap where Word adds it). Word sizes a single-spaced line
    /// as ascent + descent, so using the real font's values keeps PDF line heights close to Word's
    /// even though the text is drawn with a standard-14 substitute.
    /// </summary>
    public static (double Ascent, double Descent) LineMetrics(string? name)
    {
        string n = (name ?? "").Trim().ToLower(CultureInfo.InvariantCulture);
        return n switch
        {
            _ when n.StartsWith("calibri") => (0.952, 0.269),           // 1.221
            _ when n.StartsWith("aptos") => (0.939, 0.271),             // 1.210
            _ when n.StartsWith("cambria") => (0.950, 0.222),           // 1.172
            _ when n.StartsWith("arial") || n.StartsWith("helvetica") => (0.938, 0.212), // 1.150
            _ when n.StartsWith("times") => (0.933, 0.216),             // 1.149
            _ when n.StartsWith("courier") => (0.833, 0.300),           // 1.133
            _ when n.StartsWith("segoe ui") => (1.079, 0.251),          // 1.330
            _ when n.StartsWith("verdana") || n.StartsWith("tahoma") => (1.005, 0.210), // 1.215
            _ when n.StartsWith("georgia") => (0.917, 0.219),           // 1.136
            _ when n.StartsWith("consolas") => (0.743, 0.257 + 0.171),  // 1.171
            _ => (0.93, 0.22)                                           // previous generic value
        };
    }

    public static FontFamilyKind Classify(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return FontFamilyKind.Sans;
        string n = name.ToLower(CultureInfo.InvariantCulture);

        if (n.Contains("courier") || n.Contains("consolas") || n.Contains("mono") || n.Contains("lucida console")
            || n.Contains("menlo") || n.Contains("monaco"))
            return FontFamilyKind.Mono;

        if (n.Contains("times") || n.Contains("georgia") || n.Contains("cambria") || n.Contains("garamond")
            || n.Contains("palatino") || n.Contains("book antiqua") || n.Contains("bookman") || n.Contains("century")
            || n.Contains("serif") && !n.Contains("sans") || n.Contains("minion") || n.Contains("constantia")
            || n.Contains("baskerville") || n.Contains("didot"))
            return FontFamilyKind.Serif;

        return FontFamilyKind.Sans;
    }
}
