/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  10/07/2025         EPPlus Software AB           EPPlus.Fonts.OpenType 1.0
 *************************************************************************************************/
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
using EPPlus.Export.Pdf.Settings;
using EPPlus.Export.Pdf.Helpers;
using System;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfInfoObject : PdfObject
    {
        private PdfDocumentInfo _info;

        internal string Title;
        internal string LicenseType;
        internal string LicenseHolder;
        internal string Author;

        public PdfInfoObject(int objectNumber, PdfDocumentInfo documentInfo, int version = 0) : base(objectNumber, version)
        {
            _info = documentInfo;
        }

        private string Body()
        {
            var dto = _info.Date;
            var offset = dto.Offset;
            string sign = offset < TimeSpan.Zero ? "-" : "+";
            offset = offset.Duration();
            string pdfDate = string.Format("D:{0:yyyyMMddHHmmss}{1}{2:00}'{3:00}'", dto.DateTime, sign, offset.Hours, offset.Minutes);

            return $"<< /Title {_info.Title.ToPdfTextString()}\n" +
                   $"   /Author {_info.Author.ToPdfTextString()}\n" +
                   $"   /Subject {_info.Subject.ToPdfTextString()}\n" +
                   $"   /Keywords {_info.Keywords.ToPdfTextString()}\n" +
                   $"   /Creator {_info.Creator.ToPdfTextString()}\n" +
                   $"   /Producer {_info.Producer.ToPdfLiteral()}\n" +
                   $"   /CreationDate ({pdfDate})\n" +
                   $"   /ModDate ({pdfDate})\n" +
                   $"   /Trapped /{_info.Trapped} >>";
        }

        protected override void WriteBody(PdfWriter w) => w.Text(Body());
    }
}