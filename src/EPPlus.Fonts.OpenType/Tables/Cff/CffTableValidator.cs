/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           CFF table: header, Top DICT and charset
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.FontValidation;
using System;

namespace EPPlus.Fonts.OpenType.Tables.Cff
{
    /// <summary>
    /// Validates the 'CFF ' table. This is an optional table, only present in fonts with CFF
    /// outlines (sfnt version 'OTTO').
    /// </summary>
    internal class CffTableValidator : TableValidatorBase<CffTable>
    {
        public override Type TableType => typeof(CffTable);
        public override string TableName => TableNames.Cff;

        public override TableValidationResult Validate(CffTable table, FontValidationContext context)
        {
            var result = new TableValidationResult { TableName = TableName, LogLevel = base.LogLevel };

            // 1. Header: major version 1 (CFF2 is a separate table), header at least 4 bytes
            if (table.MajorVersion != 1)
            {
                result.AddMessage(FontValidationSeverity.Error,
                    $"CFF major version is {table.MajorVersion}. Only version 1 is valid in a 'CFF ' table.");
            }
            if (table.HeaderSize < 4)
            {
                result.AddMessage(FontValidationSeverity.Error,
                    $"CFF header size is {table.HeaderSize}. It must be at least 4.");
            }

            // 2. An OpenType font holds exactly one font in its CFF table
            if (table.FontCount != 1)
            {
                result.AddMessage(FontValidationSeverity.Error,
                    $"The CFF Name INDEX holds {table.FontCount} fonts. A CFF table in an OpenType font must hold exactly one.");
            }

            // 3. Type 2 charstrings
            if (table.TopDict != null && table.TopDict.CharstringType != 2)
            {
                result.AddMessage(FontValidationSeverity.Error,
                    $"CFF CharstringType is {table.TopDict.CharstringType}. OpenType requires Type 2 charstrings.");
            }

            // 4. The number of glyphs must match maxp.numGlyphs
            var maxp = context.Font.MaxpTable;
            if (maxp != null && table.GlyphCount != maxp.numGlyphs)
            {
                result.AddMessage(FontValidationSeverity.Error,
                    $"The CFF table has {table.GlyphCount} glyphs, but maxp.numGlyphs is {maxp.numGlyphs}.");
            }

            // 5. A CID-keyed font must have a charset in the table: the CIDs of its glyphs
            if (table.IsCidKeyed && (table.Charset == null || table.Charset.IsPredefined))
            {
                result.AddMessage(FontValidationSeverity.Error,
                    "The CFF font is CID-keyed but uses a predefined charset. A CID-keyed font must list the CID of every glyph.");
            }

            return result;
        }
    }
}
