using EPPlus.Export.Pdf.Helpers;
using System;
using System.Reflection;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfIccProfileStream : PdfObject
    {
        internal const string SRgbOutputConditionIdentifier = "sRGB IEC61966-2.1";
        private const string SRgbResourceName = "EPPlus.Export.Pdf.Resources.sRGB.icc";
        private const string CmykResourceName = "EPPlus.Export.Pdf.Resources.CGATS001Compat.icc";
        private static byte[] _sRgbBytes;
        private static byte[] _cmykBytes;

        private readonly byte[] _profile;
        private readonly int _components;

        private PdfIccProfileStream(int objectNumber, byte[] profile, int components, int version)
            : base(objectNumber, version)
        {
            _profile = profile;
            _components = components;
        }

        // sRGB IEC61966-2.1 (3 components) - the PDF/A output intent's destination profile.
        internal static PdfIccProfileStream CreateSRgb(int objectNumber, int version = 0)
            => new PdfIccProfileStream(objectNumber, Load(SRgbResourceName, ref _sRgbBytes), 3, version);

        // CGATS001Compat / SWOP CMYK (4 components) - the ICCBased colour space for CMYK images.
        internal static PdfIccProfileStream CreateCmyk(int objectNumber, int version = 0)
            => new PdfIccProfileStream(objectNumber, Load(CmykResourceName, ref _cmykBytes), 4, version);

        private static byte[] Load(string resourceName, ref byte[] cache)
        {
            if (cache != null) return cache;
            var asm = typeof(PdfIccProfileStream).GetTypeInfo().Assembly;
            using (var s = asm.GetManifestResourceStream(resourceName))
            {
                if (s == null)
                {
                    throw new InvalidOperationException($"Embedded ICC profile '{resourceName}' was not found. Ensure the matching .icc is included as an EmbeddedResource.");
                }
                var buf = new byte[s.Length];
                int read = 0, n;
                while ((n = s.Read(buf, read, buf.Length - read)) > 0)
                {
                    read += n;
                }
                cache = buf;
            }
            return cache;
        }

        protected override void WriteBody(PdfWriter w)
        {
            var body = PdfFlate.Compress(_profile, w.CompressionLevel);
            if (body.Length < _profile.Length)
            {
                w.Text($"<< /N {_components.ToPdfStringF0()} /Filter /FlateDecode /Length {body.Length.ToPdfStringF0()} >>\nstream\n");
            }
            else
            {
                body = _profile;
                w.Text($"<< /N {_components.ToPdfStringF0()} /Length {_profile.Length.ToPdfStringF0()} >>\nstream\n");
            }
            w.Bytes(body);
            w.Text("\nendstream");
        }
    }
}