/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  6/4/2022         EPPlus Software AB           ExcelTable Html Export
 *************************************************************************************************/
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Interfaces;
using System;
using System.IO;

namespace OfficeOpenXml.Export.HtmlExport
{
    internal class HtmlImage
    {
        public int WorksheetId { get; set; }
        public ExcelPicture Picture { get; set; }
        public int FromRow { get; set; }
        public int FromRowOff { get; set; }
        public int ToRow { get; set; }
        public int ToRowOff { get; set; }
        public int FromColumn { get; set; }
        public int FromColumnOff { get; set; }
        public int ToColumn { get; set; }
        public int ToColumnOff { get; set; }

        /// <summary>
        /// The image to export. Set by <see cref="LoadImage(HtmlPictureSettings)"/>.
        /// </summary>
        internal ExcelImage Image { get; private set; }
        /// <summary>
        /// The hash of the image data. Set by <see cref="LoadImage(HtmlPictureSettings)"/>.
        /// </summary>
        internal string ImageHash { get; private set; }
        /// <summary>
        /// The file name of the image, without extension. Set by <see cref="LoadImage(HtmlPictureSettings)"/>.
        /// </summary>
        internal string FileName { get; private set; }

        /// <summary>
        /// Loads the image data to export.
        /// An embedded picture uses the image in the package.
        /// A picture that is only linked is loaded only if <see cref="HtmlPictureSettings.IncludeLinkedPictures"/> is true.
        /// </summary>
        /// <param name="settings">The picture settings of the export</param>
        /// <returns>True if the picture has image data and can be exported, otherwise false.</returns>
        internal bool LoadImage(HtmlPictureSettings settings)
        {
            if (Image != null) return true;

            if (Picture.Part != null && Picture.Image?.ImageBytes != null)
            {
                Image = Picture.Image;
                ImageHash = ((IPictureContainer)Picture).ImageHash;
                FileName = GetFileNameWithoutExtension(Picture.Part.Uri.OriginalString);
                return true;
            }

            if (settings.IncludeLinkedPictures == false || Picture.LinkedImageRel == null)
            {
                return false;
            }

            var linkUri = Picture.LinkedImageRel.TargetUri;
            byte[] imageBytes;
            ePictureType type;
            if (Picture.Image?.ImageBytes != null && Picture.Image.Type.HasValue)
            {
                //The picture was added as a link by the application in this session, so the image has already been read.
                imageBytes = Picture.Image.ImageBytes;
                type = Picture.Image.Type.Value;
            }
            else if (LinkedPictureReader.TryRead(linkUri, GetWorkbookDirectory(), out imageBytes, out type) == false)
            {
                return false;
            }

            try
            {
                Image = new ExcelImage(imageBytes, type);
            }
            catch (Exception)
            {
                //Not a valid image of the type given by the file extension.
                return false;
            }
            ImageHash = PictureStore.GetHash(imageBytes);
            FileName = Path.GetFileNameWithoutExtension(linkUri.IsAbsoluteUri ? linkUri.LocalPath : Uri.UnescapeDataString(linkUri.OriginalString));
            return true;
        }

        /// <summary>
        /// The directory of the workbook file, used to resolve relative links. Null if the package was not loaded from or saved to a file.
        /// </summary>
        private string GetWorkbookDirectory()
        {
            return Picture._drawings?.Worksheet?._package?.File?.DirectoryName;
        }

        private static string GetFileNameWithoutExtension(string path)
        {
            var fi = new FileInfo(path);
            return fi.Name.Substring(0, fi.Name.Length - fi.Extension.Length);
        }
    }
}
