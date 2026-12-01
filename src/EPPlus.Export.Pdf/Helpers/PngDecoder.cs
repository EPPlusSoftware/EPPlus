/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.Export.Pdf.DocumentObjects;
using System.IO;
using System.Text;

namespace EPPlus.Export.Pdf.Helpers
{
    internal static class PngDecoder
    {
        private static readonly byte[] _pngSignature = { 137, 80, 78, 71, 13, 10, 26, 10 };
        internal static bool IsPng(byte[] d)
        {
            if (d == null || d.Length < _pngSignature.Length) return false;
            for (int i = 0; i < _pngSignature.Length; i++)
                if (d[i] != _pngSignature[i]) return false;
            return true;
        }

        internal static bool ReadPngHeader(byte[] d, out int width, out int height, out int bitDepth, out int colorType, out int interlace)
        {
            width = height = bitDepth = colorType = interlace = 0;
            if (!IsPng(d)) return false;
            int p = _pngSignature.Length;
            if (p + 8 + 13 > d.Length) return false;
            if (Ascii(d, p + 4, 4) != "IHDR") return false;
            int q = p + 8;
            width = ReadBE32(d, q);
            height = ReadBE32(d, q + 4);
            bitDepth = d[q + 8];
            colorType = d[q + 9];
            interlace = d[q + 12];
            if (!ImageLimits.IsAllowed(width, height, 4)) return false;
            return true;
        }

        internal static byte[] ReadPngIdat(byte[] d, out byte[] palette)
        {
            palette = null;
            using (var idat = new MemoryStream())
            {
                int p = _pngSignature.Length;
                while (p + 8 <= d.Length)
                {
                    int len = ReadBE32(d, p);
                    string type = Ascii(d, p + 4, 4);
                    int dataStart = p + 8;
                    long end = (long)dataStart + len + 4;
                    if (len < 0 || end > d.Length) break;
                    if (type == "PLTE")
                    {
                        palette = new byte[len];
                        System.Array.Copy(d, dataStart, palette, 0, len);
                    }
                    else if (type == "IDAT")
                    {
                        idat.Write(d, dataStart, len);
                    }
                    else if (type == "IEND")
                    {
                        break;
                    }
                    p = dataStart + len + 4;
                }
                return idat.ToArray();
            }
        }

        internal static void DecodePngTruecolor(byte[] pngBytes, int width, int height, bool blackAndWhite, out byte[] deflatedRgb)
        {
            const int channels = 3;
            if (!ImageLimits.IsAllowed(width, height, channels))
                throw new InvalidDataException("PNG dimensions exceed the allowed limit.");
            int stride = width * channels;
            long maxFiltered = (long)height * (stride + 1);
            byte[] filtered = PdfFlate.Decompress(ReadPngIdat(pngBytes, out byte[] _), maxFiltered);
            var rgb = new byte[width * height * channels];
            var prev = new byte[stride];
            var cur = new byte[stride];
            int pos = 0, ci = 0;
            for (int y = 0; y < height; y++)
            {
                int filter = pos < filtered.Length ? filtered[pos++] : 0;
                for (int x = 0; x < stride; x++)
                {
                    int raw = pos < filtered.Length ? filtered[pos++] : 0;
                    int a = x >= channels ? cur[x - channels] : 0;
                    int b = prev[x];
                    int c = x >= channels ? prev[x - channels] : 0;
                    int val;
                    switch (filter)
                    {
                        case 1: val = raw + a; break;
                        case 2: val = raw + b; break;
                        case 3: val = raw + ((a + b) >> 1); break;
                        case 4: val = raw + Paeth(a, b, c); break;
                        default: val = raw; break;
                    }
                    cur[x] = (byte)(val & 0xFF);
                }
                System.Array.Copy(cur, 0, rgb, ci, stride);
                ci += stride;
                var swap = prev; prev = cur; cur = swap;
            }
            if (blackAndWhite)
                PdfImageXObject.GrayscaleRgb(rgb);
            deflatedRgb = PdfFlate.CompressLeaveOpen(rgb);
        }

        internal static void DecodePngWithAlpha(byte[] pngBytes, int width, int height, bool blackAndWhite, int colorType, out byte[] deflatedColor, out byte[] deflatedAlpha)
        {
            int channels = colorType == 6 ? 4 : 2;
            int colorChannels = colorType == 6 ? 3 : 1;
            if (!ImageLimits.IsAllowed(width, height, channels))
                throw new InvalidDataException("PNG dimensions exceed the allowed limit.");
            int stride = width * channels;                            // channels = 4 or 2
            long maxFiltered = (long)height * (stride + 1);
            byte[] filtered = PdfFlate.Decompress(ReadPngIdat(pngBytes, out byte[] _), maxFiltered);
            var color = new byte[width * height * colorChannels];
            var alpha = new byte[width * height];
            var prev = new byte[stride];
            var cur = new byte[stride];
            int pos = 0, ci = 0, ai = 0;
            for (int y = 0; y < height; y++)
            {
                int filter = pos < filtered.Length ? filtered[pos++] : 0;
                for (int x = 0; x < stride; x++)
                {
                    int raw = pos < filtered.Length ? filtered[pos++] : 0;
                    int a = x >= channels ? cur[x - channels] : 0;
                    int b = prev[x];
                    int c = x >= channels ? prev[x - channels] : 0;
                    int val;
                    switch (filter)
                    {
                        case 1: //Sub
                            val = raw + a;
                            break;
                        case 2: //Up
                            val = raw + b;
                            break;
                        case 3: //Average
                            val = raw + ((a + b) >> 1);
                            break;
                        case 4: //Paeth
                            val = raw + Paeth(a, b, c);
                            break;
                        default: //None
                            val = raw;
                            break;
                    }
                    cur[x] = (byte)(val & 0xFF);
                }
                for (int x = 0; x < width; x++)
                {
                    int p = x * channels;
                    if (colorType == 6)
                    {
                        color[ci++] = cur[p];
                        color[ci++] = cur[p + 1];
                        color[ci++] = cur[p + 2];
                        alpha[ai++] = cur[p + 3];
                    }
                    else
                    {
                        color[ci++] = cur[p];
                        alpha[ai++] = cur[p + 1];
                    }
                }
                var swap = prev; prev = cur; cur = swap;
            }
            if (blackAndWhite && colorType == 6)
                PdfImageXObject.GrayscaleRgb(color);
            deflatedColor = PdfFlate.CompressLeaveOpen(color);
            deflatedAlpha = PdfFlate.CompressLeaveOpen(alpha);
        }

        internal static bool TryReadChunk(byte[] d, string chunkType, out byte[] data)
        {
            data = null;
            if (!IsPng(d)) return false;
            int p = _pngSignature.Length;
            while (p + 8 <= d.Length)
            {
                int len = ReadBE32(d, p);
                string type = Ascii(d, p + 4, 4);
                int dataStart = p + 8;
                long end = (long)dataStart + len + 4;
                if (len < 0 || end > d.Length) break;
                if (type == chunkType)
                {
                    data = new byte[len];
                    System.Array.Copy(d, dataStart, data, 0, len);
                    return true;
                }
                if (type == "IEND") break;
                p = dataStart + len + 4;
            }
            return false;
        }

        internal static bool DecodeIndexedAlpha(byte[] pngBytes, int width, int height, int bitDepth, out byte[] deflatedAlpha)
        {
            deflatedAlpha = null;
            if (!TryReadChunk(pngBytes, "tRNS", out byte[] trns) || trns == null || trns.Length == 0)
                return false;
            if (!ImageLimits.IsAllowed(width, height, 1)) return false;
            int stride = (width * bitDepth + 7) / 8;
            long maxFiltered = (long)height * (stride + 1);
            byte[] filtered = PdfFlate.Decompress(ReadPngIdat(pngBytes, out byte[] _), maxFiltered);
            const int bpp = 1;
            var prev = new byte[stride];
            var cur = new byte[stride];
            var alpha = new byte[width * height];
            int pos = 0, ai = 0;
            for (int y = 0; y < height; y++)
            {
                int filter = pos < filtered.Length ? filtered[pos++] : 0;
                for (int x = 0; x < stride; x++)
                {
                    int raw = pos < filtered.Length ? filtered[pos++] : 0;
                    int a = x >= bpp ? cur[x - bpp] : 0;
                    int b = prev[x];
                    int c = x >= bpp ? prev[x - bpp] : 0;
                    int val;
                    switch (filter)
                    {
                        case 1: //Sub
                            val = raw + a;
                            break;
                        case 2: //Up
                            val = raw + b;
                            break;
                        case 3: //Average
                            val = raw + ((a + b) >> 1);
                            break;
                        case 4: //Paeth
                            val = raw + Paeth(a, b, c);
                            break;
                        default: //None
                            val = raw;
                            break;
                    }
                    cur[x] = (byte)(val & 0xFF);
                }
                for (int x = 0; x < width; x++)
                {
                    int index = GetSample(cur, x, bitDepth);
                    alpha[ai++] = index < trns.Length ? trns[index] : (byte)255;
                }
                var swap = prev; prev = cur; cur = swap;
            }
            deflatedAlpha = PdfFlate.CompressLeaveOpen(alpha);
            return true;
        }

        private static int GetSample(byte[] scanline, int x, int bitDepth)
        {
            switch (bitDepth)
            {
                case 8:
                    return scanline[x];
                case 4:
                    {
                        int b = scanline[x >> 1];
                        return (x & 1) == 0 ? (b >> 4) & 0x0F : b & 0x0F;
                    }
                case 2:
                    {
                        int b = scanline[x >> 2];
                        int shift = 6 - 2 * (x & 3);
                        return (b >> shift) & 0x03;
                    }
                case 1:
                    {
                        int b = scanline[x >> 3];
                        int shift = 7 - (x & 7);
                        return (b >> shift) & 0x01;
                    }
                default:
                    return scanline[x];
            }
        }

        internal static int Paeth(int a, int b, int c)
        {
            int p = a + b - c;
            int pa = p > a ? p - a : a - p;
            int pb = p > b ? p - b : b - p;
            int pc = p > c ? p - c : c - p;
            if (pa <= pb && pa <= pc) return a;
            return pb <= pc ? b : c;
        }

        private static readonly char[] _hex = "0123456789ABCDEF".ToCharArray();
        internal static string ToHex(byte[] bytes)
        {
            if (bytes == null) return "";
            var sb = new StringBuilder(bytes.Length * 2);
            foreach (var b in bytes)
            {
                sb.Append(_hex[b >> 4]);
                sb.Append(_hex[b & 0x0F]);
            }
            return sb.ToString();
        }

        internal static int ReadBE32(byte[] d, int i) => (d[i] << 24) | (d[i + 1] << 16) | (d[i + 2] << 8) | d[i + 3];
        internal static string Ascii(byte[] d, int i, int len) => Encoding.ASCII.GetString(d, i, len);
    }
}
