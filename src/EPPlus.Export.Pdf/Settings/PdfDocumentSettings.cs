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
using EPPlus.Fonts.OpenType;
using System;
using System.Collections.Generic;

namespace EPPlus.Export.Pdf.Settings
{
    internal class PdfDocumentSettings
    {
        internal OpenTypeFontEngine FontEngine;
        internal List<string> FontDirectories;
        internal bool SearchSystemDirectories;
        internal PdfFontEmbedding FontEmbedding;
        internal string defaultFontName;
        internal int FirstPageNumber;
        internal bool Debug;
        internal bool PrintAsText;
        internal string LicenseType;
        internal string LicenseHolder;
        internal string Title;
        internal string Author;
        internal bool BlackAndWhite;
        internal string BookmarkNamePrefix;
        internal bool SuppressFormFieldDetection;
        internal PdfCompressionLevel CompressionLevel;
        internal PdfArchiveFormat ArchiveFormat;
        internal DateTime ExportTime;
        internal string Language;

        internal static PdfDocumentSettings From(PdfRenderSettings s)
        {
            return new PdfDocumentSettings
            {
                FontEngine = s.FontEngine,
                FontDirectories = s.FontDirectories,
                SearchSystemDirectories = s.SearchSystemDirectories,
                FontEmbedding = s.FontEmbedding,
                defaultFontName = s.defaultFontName,
                FirstPageNumber = s.FirstPageNumber,
                Debug = s.Debug,
                PrintAsText = s.PrintAsText,
                LicenseType = s.LicenseType,
                LicenseHolder = s.LicenseHolder,
                Title = s.Title,
                Author = s.Author,
                BlackAndWhite = s.BlackAndWhite,
                BookmarkNamePrefix = s.BookmarkNamePrefix,
                SuppressFormFieldDetection = s.SuppressFormFieldDetection,
                CompressionLevel = s.CompressionLevel,
                ArchiveFormat = s.ArchiveFormat,
                ExportTime = s.ExportTime,
                Language = s.Language,
            };
        }

    }
}
