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
namespace EPPlus.Export.Pdf.Layout
{
    internal struct LinkDrawInfo
    {
        public double X, Y, Width, Height;
        public string Uri;
        public string TargetSheet;
        public int TargetRow;
        public int TargetColumn;
        public string ToolTip;
    }
}
