/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/15/2026         EPPlus Software AB           Linked pictures in html export
 *************************************************************************************************/
using OfficeOpenXml.Drawing;
using System;
using System.IO;

namespace OfficeOpenXml.Export.HtmlExport
{
    /// <summary>
    /// Reads the image file of a linked picture, when the user has opted in with <see cref="HtmlDrawingSettings.IncludeLinkedPictures"/>.
    /// The link target comes from the workbook and is read as is. By enabling the setting, the user takes responsibility for what is read.
    /// </summary>
    internal static class LinkedPictureReader
    {
        /// <summary>
        /// Reads a linked image file.
        /// </summary>
        /// <param name="linkUri">The target of the link relationship</param>
        /// <param name="workbookDirectory">The directory of the workbook, used to resolve relative links. Null if the workbook was not loaded from or saved to a file.</param>
        /// <param name="imageBytes">The image data</param>
        /// <param name="type">The picture type</param>
        /// <returns>True if the file was read, false if the link is not a file path or the file can't be read.</returns>
        internal static bool TryRead(Uri linkUri, string workbookDirectory, out byte[] imageBytes, out ePictureType type)
        {
            imageBytes = null;
            type = default;

            if (TryGetFilePath(linkUri, workbookDirectory, out string path) == false)
            {
                return false;
            }

            try
            {
                type = PictureStore.GetPictureType(Path.GetExtension(path));
                if (File.Exists(path) == false)
                {
                    return false;
                }

                imageBytes = File.ReadAllBytes(path);
                if (type == ePictureType.Emz || type == ePictureType.Wmz)
                {
                    imageBytes = ImageReader.ExtractImage(imageBytes, out ePictureType? extractedType);
                    if (extractedType.HasValue == false)
                    {
                        imageBytes = null;
                        return false;
                    }
                    type = extractedType.Value;
                }
                return true;
            }
            catch (Exception)
            {
                //Unsupported extension, access denied, IO error or invalid compressed image.
                imageBytes = null;
                return false;
            }
        }

        /// <summary>
        /// Gets the file system path of a link, including UNC paths and paths on network drives.
        /// A relative link is resolved against the directory of the workbook, as Excel does. It is never resolved against the current directory of the process.
        /// Links with other schemes than file, like http, are not supported.
        /// </summary>
        /// <param name="linkUri">The target of the link relationship</param>
        /// <param name="workbookDirectory">The directory of the workbook. If null, relative links are not resolved.</param>
        /// <param name="path">The full path of the file</param>
        /// <returns>True if the link could be resolved to a file path.</returns>
        internal static bool TryGetFilePath(Uri linkUri, string workbookDirectory, out string path)
        {
            path = null;
            if (linkUri == null)
            {
                return false;
            }

            if (linkUri.IsAbsoluteUri)
            {
                if (linkUri.IsFile == false || string.IsNullOrEmpty(linkUri.LocalPath))
                {
                    return false;
                }
                path = linkUri.LocalPath;
                return true;
            }

            if (string.IsNullOrEmpty(workbookDirectory))
            {
                return false;
            }

            var relativePath = Uri.UnescapeDataString(linkUri.OriginalString);
            if (string.IsNullOrEmpty(relativePath))
            {
                return false;
            }

            try
            {
                relativePath = relativePath.Replace('/', Path.DirectorySeparatorChar).Replace('\\', Path.DirectorySeparatorChar);
                path = Path.GetFullPath(Path.Combine(workbookDirectory, relativePath));
                return true;
            }
            catch (Exception)
            {
                //Invalid characters in the path.
                path = null;
                return false;
            }
        }
    }
}
