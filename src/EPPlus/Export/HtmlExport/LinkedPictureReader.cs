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
    /// Reads the image file of a linked picture, when the user has opted in with <see cref="HtmlPictureSettings.IncludeLinkedPictures"/>.
    /// The link target comes from the workbook, so only absolute paths on a local drive are read.
    /// </summary>
    internal static class LinkedPictureReader
    {
        /// <summary>
        /// Reads a linked image file.
        /// </summary>
        /// <param name="linkUri">The target of the link relationship</param>
        /// <param name="imageBytes">The image data</param>
        /// <param name="type">The picture type</param>
        /// <returns>True if the file was read, false if the link is not an allowed local path or the file can't be read.</returns>
        internal static bool TryRead(Uri linkUri, out byte[] imageBytes, out ePictureType type)
        {
            imageBytes = null;
            type = default;

            if (TryGetLocalPath(linkUri, out string path) == false)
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
        /// Gets the local file system path of a link.
        /// Relative links, other schemes than file, UNC paths, device paths and paths on network drives are rejected.
        /// </summary>
        internal static bool TryGetLocalPath(Uri linkUri, out string path)
        {
            path = null;
            if (linkUri == null || linkUri.IsAbsoluteUri == false || linkUri.IsFile == false || linkUri.IsUnc)
            {
                return false;
            }

            var localPath = linkUri.LocalPath;
            if (string.IsNullOrEmpty(localPath) ||
                localPath.StartsWith(@"\\", StringComparison.Ordinal) ||
                localPath.StartsWith("//", StringComparison.Ordinal) ||
                Path.IsPathRooted(localPath) == false ||
                IsOnNetworkDrive(localPath))
            {
                return false;
            }

            path = localPath;
            return true;
        }

        private static bool IsOnNetworkDrive(string path)
        {
            try
            {
                var root = Path.GetPathRoot(path);
                if (string.IsNullOrEmpty(root))
                {
                    return true;
                }
                return new DriveInfo(root).DriveType == DriveType.Network;
            }
            catch (Exception)
            {
                //If the drive can't be determined, the path is not read.
                return true;
            }
        }
    }
}
