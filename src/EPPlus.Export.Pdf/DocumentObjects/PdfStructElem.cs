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
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfStructElem : PdfObject
    {
        internal string S;
        internal int ParentObjectNumber;
        internal int PageObjectNumber;
        internal int Mcid = -1;
        internal List<int> Kids;

        public PdfStructElem(int objectNumber, string s, int parentObjectNumber, int version = 0)
            : base(objectNumber, version)
        {
            S = s;
            ParentObjectNumber = parentObjectNumber;
        }

        protected override void WriteBody(PdfWriter w)
        {
            var sb = new StringBuilder();
            sb.Append($"<< /Type /StructElem /S /{S}");
            sb.Append($" /P {ParentObjectNumber.ToPdfStringF0()} 0 R");
            if (PageObjectNumber > 0)
                sb.Append($" /Pg {PageObjectNumber.ToPdfStringF0()} 0 R");
            if (Kids != null && Kids.Count > 0)
                sb.Append($" /K [ {string.Join(" ", Kids.Select(k => k.ToPdfStringF0() + " 0 R"))} ]");
            else if (Mcid >= 0)
                sb.Append($" /K {Mcid.ToPdfStringF0()}");
            sb.Append(" >>");
            w.Text(sb.ToString());
        }
    }
}