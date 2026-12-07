using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

namespace WordToPdf.Pdf;

/// <summary>
/// Minimal PDF 1.7 (ISO 32000-1) file writer: indirect objects, FlateDecode streams,
/// a classic cross-reference table and a trailer with a file identifier.
/// </summary>
internal sealed class PdfWriter
{
    private readonly List<byte[]?> _objects = new();

    /// <summary>Reserves an object number so it can be referenced before its body is known.</summary>
    public int Reserve()
    {
        _objects.Add(null);
        return _objects.Count; // object numbers start at 1
    }

    /// <summary>Sets the body (text between "obj" and "endobj") of a reserved object.</summary>
    public void Set(int id, string body)
    {
        _objects[id - 1] = Encoding.Latin1.GetBytes(body);
    }

    public int Add(string body)
    {
        int id = Reserve();
        Set(id, body);
        return id;
    }

    /// <summary>Adds a stream object. <paramref name="dictEntries"/> holds extra dictionary entries (no brackets).</summary>
    public int AddStream(string dictEntries, byte[] data, bool compress = true)
    {
        int id = Reserve();
        SetStream(id, dictEntries, data, compress);
        return id;
    }

    public void SetStream(int id, string dictEntries, byte[] data, bool compress = true)
    {
        byte[] payload = data;
        string filter = "";
        if (compress && data.Length > 0)
        {
            using var ms = new MemoryStream();
            using (var z = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true))
                z.Write(data, 0, data.Length);
            payload = ms.ToArray();
            filter = "/Filter /FlateDecode ";
        }

        var head = $"<< {dictEntries} {filter}/Length {payload.Length} >>\nstream\n";
        var tail = "\nendstream";
        using var body = new MemoryStream();
        body.Write(Encoding.Latin1.GetBytes(head));
        body.Write(payload);
        body.Write(Encoding.Latin1.GetBytes(tail));
        _objects[id - 1] = body.ToArray();
    }

    public void Save(Stream output, int rootId, int infoId)
    {
        using var buffer = new MemoryStream();
        void Write(string s) => buffer.Write(Encoding.Latin1.GetBytes(s));

        Write("%PDF-1.7\n");
        // Binary marker comment: tells transfer tools the file contains binary data (ISO 32000-1, 7.5.2).
        buffer.Write(new byte[] { (byte)'%', 0xE2, 0xE3, 0xCF, 0xD3, (byte)'\n' });

        var offsets = new long[_objects.Count];
        for (int i = 0; i < _objects.Count; i++)
        {
            var obj = _objects[i] ?? throw new InvalidOperationException($"PDF object {i + 1} was reserved but never set.");
            offsets[i] = buffer.Position;
            Write($"{i + 1} 0 obj\n");
            buffer.Write(obj);
            Write("\nendobj\n");
        }

        long xrefPos = buffer.Position;
        Write($"xref\n0 {_objects.Count + 1}\n");
        Write("0000000000 65535 f \n"); // each entry is exactly 20 bytes
        foreach (var off in offsets)
            Write(off.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");

        byte[] idBytes = MD5.HashData(buffer.ToArray());
        string idHex = Convert.ToHexString(idBytes);

        Write($"trailer\n<< /Size {_objects.Count + 1} /Root {rootId} 0 R /Info {infoId} 0 R /ID [<{idHex}> <{idHex}>] >>\n");
        Write($"startxref\n{xrefPos}\n%%EOF\n");

        buffer.Position = 0;
        buffer.CopyTo(output);
    }

    // ------------------------------------------------------------ helpers

    /// <summary>Formats a number for PDF content (no exponent, trimmed).</summary>
    public static string N(double v)
    {
        if (double.IsNaN(v) || double.IsInfinity(v)) v = 0;
        string s = v.ToString("0.####", CultureInfo.InvariantCulture);
        return s == "-0" ? "0" : s;
    }

    /// <summary>Encodes text as a PDF text string (UTF-16BE with BOM) in hexadecimal form, ISO 32000-1 7.9.2.2.</summary>
    public static string TextString(string s)
    {
        var bytes = Encoding.BigEndianUnicode.GetBytes(s);
        var sb = new StringBuilder("<FEFF");
        foreach (var b in bytes) sb.Append(b.ToString("X2", CultureInfo.InvariantCulture));
        sb.Append('>');
        return sb.ToString();
    }

    /// <summary>Formats a date as a PDF date string, ISO 32000-1 7.9.4.</summary>
    public static string DateString(DateTimeOffset d)
    {
        var u = d.ToUniversalTime();
        return $"(D:{u:yyyyMMddHHmmss}Z)";
    }
}
