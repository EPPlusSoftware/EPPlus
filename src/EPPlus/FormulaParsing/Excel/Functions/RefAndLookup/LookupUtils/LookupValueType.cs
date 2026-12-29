/*************************************************************************************************
 Required Notice: Copyright (C) EPPlus Software AB. 
 This software is licensed under PolyForm Noncommercial License 1.0.0 
 and may only be used for noncommercial purposes 
 https://polyformproject.org/licenses/noncommercial/1.0.0/

 A commercial license to use this software can be purchased at https://epplussoftware.com
*************************************************************************************************
 Date               Author                       Change
*************************************************************************************************
 28/12/2026        EPPlus Software AB           EPPlus v8
*************************************************************************************************/
namespace OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup.LookupUtils
{
    /// <summary>
    /// The types of values in a lookup, in the order Excel sorts them.
    /// </summary>
    internal enum LookupValueType
    {
        Number,
        Text,
        Logical,
        Error,
        Blank
    }
}
