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
    internal class PdfStructParentTree : PdfObject
    {
        internal readonly List<KeyValuePair<int, List<int>>> Entries = new List<KeyValuePair<int, List<int>>>();

        public PdfStructParentTree(int objectNumber, int version = 0) : base(objectNumber, version) { }

        protected override void WriteBody(PdfWriter w)
        {
            var sb = new StringBuilder();
            sb.Append("<< /Nums [");
            foreach (var e in Entries)
                sb.Append($" {e.Key.ToPdfStringF0()} [ {string.Join(" ", e.Value.Select(n => n.ToPdfStringF0() + " 0 R"))} ]");
            sb.Append(" ] >>");
            w.Text(sb.ToString());
        }
    }
}