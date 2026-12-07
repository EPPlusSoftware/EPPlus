using EPPlus.Export.Pdf.Helpers;
using System;
using System.Reflection;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfIccProfileStream : PdfObject
    {
        internal const string SRgbOutputConditionIdentifier = "sRGB IEC61966-2.1";
        private const string SRgbResourceName = "EPPlus.Export.Pdf.Resources.sRGB.icc";
        private static byte[] _sRgbBytes;

        private readonly byte[] _profile;
        private readonly int _components;

        private PdfIccProfileStream(int objectNumber, byte[] profile, int components, int version)
            : base(objectNumber, version)
        {
            _profile = profile;
            _components = components;
        }

        internal static PdfIccProfileStream CreateSRgb(int objectNumber, int version = 0) => new PdfIccProfileStream(objectNumber, LoadSRgb(), 3, version);

        private static byte[] LoadSRgb()
        {
            if (_sRgbBytes != null) return _sRgbBytes;
            var asm = typeof(PdfIccProfileStream).GetTypeInfo().Assembly;
            using (var s = asm.GetManifestResourceStream(SRgbResourceName))
            {
                if (s == null)
                {
                    throw new InvalidOperationException( $"Embedded ICC profile '{SRgbResourceName}' was not found. Ensure Resources\\sRGB.icc is included as an EmbeddedResource.");
                }
                var buf = new byte[s.Length];
                int read = 0, n;
                while ((n = s.Read(buf, read, buf.Length - read)) > 0)
                {
                    read += n;
                }
                _sRgbBytes = buf;
            }
            return _sRgbBytes;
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