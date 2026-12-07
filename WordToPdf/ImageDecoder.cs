using System.IO.Compression;
using System.Text;

namespace WordToPdf.Pdf;

/// <summary>An image prepared for embedding as a PDF image XObject (ISO 32000-1, 8.9).</summary>
internal sealed class PdfImage
{
    public int Width;
    public int Height;
    public string ColorSpace = "/DeviceRGB";
    public int BitsPerComponent = 8;
    public byte[] Data = Array.Empty<byte>();   // JPEG file bytes (DCTDecode) or raw 8-bit samples
    public bool IsJpeg;
    public string? Decode;                      // e.g. "[1 0 1 0 1 0 1 0]" for Adobe CMYK JPEGs
    public byte[]? Alpha;                       // 8-bit alpha plane, written as a soft mask
}

/// <summary>Reads JPEG (passed through as DCTDecode) and PNG (decoded to raw samples) images.</summary>
internal static class ImageDecoder
{
    public static PdfImage? Decode(byte[] data)
    {
        try
        {
            if (data.Length > 4 && data[0] == 0xFF && data[1] == 0xD8) return Jpeg(data);
            if (data.Length > 8 && data[0] == 0x89 && data[1] == 0x50 && data[2] == 0x4E && data[3] == 0x47) return Png(data);
        }
        catch (Exception)
        {
            // An undecodable picture is skipped rather than failing the whole document.
        }
        return null;
    }

    private static PdfImage? Jpeg(byte[] d)
    {
        int i = 2;
        bool adobe = false;
        int width = 0, height = 0, comps = 0, precision = 0;

        while (i + 4 <= d.Length)
        {
            if (d[i] != 0xFF) { i++; continue; }
            byte m = d[i + 1];
            if (m == 0xFF) { i++; continue; }
            if (m == 0x00 || m == 0x01 || m == 0xD8 || (m >= 0xD0 && m <= 0xD7)) { i += 2; continue; }
            if (m == 0xD9 || m == 0xDA) break; // end of image / start of scan

            int len = (d[i + 2] << 8) | d[i + 3];
            if (m == 0xEE && len >= 12 && i + 9 <= d.Length && Encoding.ASCII.GetString(d, i + 4, 5) == "Adobe")
                adobe = true;

            bool sof = m >= 0xC0 && m <= 0xCF && m != 0xC4 && m != 0xC8 && m != 0xCC;
            if (sof && i + 10 <= d.Length)
            {
                precision = d[i + 4];
                height = (d[i + 5] << 8) | d[i + 6];
                width = (d[i + 7] << 8) | d[i + 8];
                comps = d[i + 9];
            }
            i += 2 + len;
        }

        if (width <= 0 || height <= 0 || precision != 8) return null;

        var img = new PdfImage { Width = width, Height = height, Data = d, IsJpeg = true, BitsPerComponent = 8 };
        switch (comps)
        {
            case 1: img.ColorSpace = "/DeviceGray"; break;
            case 3: img.ColorSpace = "/DeviceRGB"; break;
            case 4:
                img.ColorSpace = "/DeviceCMYK";
                if (adobe) img.Decode = "[1 0 1 0 1 0 1 0]"; // Adobe writes inverted CMYK
                break;
            default: return null;
        }
        return img;
    }

    private static int ReadInt(byte[] d, int p) => (d[p] << 24) | (d[p + 1] << 16) | (d[p + 2] << 8) | d[p + 3];

    private static int Paeth(int a, int b, int c)
    {
        int p = a + b - c;
        int pa = Math.Abs(p - a), pb = Math.Abs(p - b), pc = Math.Abs(p - c);
        if (pa <= pb && pa <= pc) return a;
        return pb <= pc ? b : c;
    }

    private static PdfImage? Png(byte[] d)
    {
        int pos = 8;
        int w = 0, h = 0, bd = 0, ct = 0, interlace = 0;
        byte[]? plte = null, trns = null;
        using var idat = new MemoryStream();

        while (pos + 8 <= d.Length)
        {
            int len = ReadInt(d, pos);
            string type = Encoding.ASCII.GetString(d, pos + 4, 4);
            int dp = pos + 8;
            if (len < 0 || dp + len > d.Length) break;

            switch (type)
            {
                case "IHDR":
                    w = ReadInt(d, dp);
                    h = ReadInt(d, dp + 4);
                    bd = d[dp + 8];
                    ct = d[dp + 9];
                    interlace = d[dp + 12];
                    break;
                case "PLTE": plte = d.AsSpan(dp, len).ToArray(); break;
                case "tRNS": trns = d.AsSpan(dp, len).ToArray(); break;
                case "IDAT": idat.Write(d, dp, len); break;
            }
            if (type == "IEND") break;
            pos = dp + len + 4; // skip CRC
        }

        if (w <= 0 || h <= 0 || interlace != 0) return null; // interlaced PNGs are not supported
        if (bd != 1 && bd != 2 && bd != 4 && bd != 8 && bd != 16) return null;

        int channels = ct switch { 0 => 1, 2 => 3, 3 => 1, 4 => 2, 6 => 4, _ => 0 };
        if (channels == 0) return null;
        if (ct == 3 && plte == null) return null;

        int bitsPerPixel = channels * bd;
        int stride = (w * bitsPerPixel + 7) / 8;
        int bpp = Math.Max(1, bitsPerPixel / 8);

        var raw = new byte[(stride + 1) * h];
        idat.Position = 0;
        using (var z = new ZLibStream(idat, CompressionMode.Decompress))
        {
            int off = 0;
            while (off < raw.Length)
            {
                int n = z.Read(raw, off, raw.Length - off);
                if (n <= 0) break;
                off += n;
            }
            if (off < raw.Length) return null;
        }

        // Undo the per-row PNG filters (PNG specification, section 9).
        for (int y = 0; y < h; y++)
        {
            int rowStart = y * (stride + 1);
            int ft = raw[rowStart];
            int cur = rowStart + 1;
            int prev = y > 0 ? rowStart - (stride + 1) + 1 : -1;
            for (int x = 0; x < stride; x++)
            {
                int a = x >= bpp ? raw[cur + x - bpp] : 0;
                int b = prev >= 0 ? raw[prev + x] : 0;
                int c = (x >= bpp && prev >= 0) ? raw[prev + x - bpp] : 0;
                int v = raw[cur + x];
                switch (ft)
                {
                    case 0: break;
                    case 1: v += a; break;
                    case 2: v += b; break;
                    case 3: v += (a + b) / 2; break;
                    case 4: v += Paeth(a, b, c); break;
                    default: return null;
                }
                raw[cur + x] = (byte)v;
            }
        }

        int Sample(int y, int idx)
        {
            int row = y * (stride + 1) + 1;
            if (bd == 8) return raw[row + idx];
            if (bd == 16) return raw[row + idx * 2];
            int bitPos = idx * bd;
            int val = raw[row + bitPos / 8];
            int shift = 8 - bd - (bitPos % 8);
            return (val >> shift) & ((1 << bd) - 1);
        }

        int Scale(int v) => bd >= 8 ? v : v * 255 / ((1 << bd) - 1);

        var img = new PdfImage { Width = w, Height = h, BitsPerComponent = 8 };
        byte[]? alpha = null;
        byte[] samples;

        if (ct == 0 || ct == 4)
        {
            img.ColorSpace = "/DeviceGray";
            samples = new byte[w * h];
            if (ct == 4) alpha = new byte[w * h];
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                {
                    samples[y * w + x] = (byte)Scale(Sample(y, x * channels));
                    if (alpha != null) alpha[y * w + x] = (byte)Scale(Sample(y, x * channels + 1));
                }
        }
        else
        {
            img.ColorSpace = "/DeviceRGB";
            samples = new byte[w * h * 3];
            if (ct == 6 || (ct == 3 && trns != null)) alpha = new byte[w * h];
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                {
                    int o = (y * w + x) * 3;
                    if (ct == 3)
                    {
                        int idx = Sample(y, x);
                        int pi = idx * 3;
                        if (pi + 2 >= plte!.Length) { samples[o] = samples[o + 1] = samples[o + 2] = 0; }
                        else { samples[o] = plte[pi]; samples[o + 1] = plte[pi + 1]; samples[o + 2] = plte[pi + 2]; }
                        if (alpha != null) alpha[y * w + x] = idx < (trns?.Length ?? 0) ? trns![idx] : (byte)255;
                    }
                    else
                    {
                        samples[o] = (byte)Scale(Sample(y, x * channels));
                        samples[o + 1] = (byte)Scale(Sample(y, x * channels + 1));
                        samples[o + 2] = (byte)Scale(Sample(y, x * channels + 2));
                        if (alpha != null) alpha[y * w + x] = (byte)Scale(Sample(y, x * channels + 3));
                    }
                }
        }

        img.Data = samples;
        if (alpha != null && alpha.Any(a => a != 255)) img.Alpha = alpha;
        return img;
    }
}
