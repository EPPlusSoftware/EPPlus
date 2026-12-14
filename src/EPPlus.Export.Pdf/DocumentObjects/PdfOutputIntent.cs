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
using EPPlus.Export.Pdf.Helpers;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfOutputIntent : PdfObject
    {
        private readonly int _destProfileObjectNumber;
        private readonly string _identifier;

        public PdfOutputIntent(int objectNumber, int destProfileObjectNumber, string identifier, int version = 0)
            : base(objectNumber, version)
        {
            _destProfileObjectNumber = destProfileObjectNumber;
            _identifier = identifier;
        }

        protected override void WriteBody(PdfWriter w)
        {
            w.Text("<< /Type /OutputIntent\n" +
                   "   /S /GTS_PDFA1\n" +
                   $"   /OutputConditionIdentifier {_identifier.ToPdfLiteral()}\n" +
                   $"   /Info {_identifier.ToPdfLiteral()}\n" +
                   $"   /DestOutputProfile {_destProfileObjectNumber.ToPdfStringF0()} 0 R >>");
        }
    }
}