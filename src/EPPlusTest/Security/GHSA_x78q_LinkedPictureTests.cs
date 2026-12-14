using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using System;
using System.IO;

namespace EPPlusTest.Security
{
    /// <summary>
    /// Regression tests for GHSA-x78q-5xm8-77c9 (linked picture targets read when a package is loaded).
    /// </summary>
    [TestClass]
    public class GHSA_x78q_LinkedPictureTests : TestBase
    {
        [ClassInitialize]
        public static void Init(TestContext context)
        {
            InitBase();
        }

        /// <summary>
        /// GHSA-x78q-5xm8-77c9: The target of a linked picture comes from the loaded package
        /// and must never be read from the file system when the package is loaded.
        /// </summary>
        [TestMethod]
        public void GHSA_x78q_LinkedPictureTargetIsNotReadOnLoad()
        {
            var secretFile = new FileInfo(Path.Combine(Path.GetTempPath(), $"epplus_ghsa_x78q_{Guid.NewGuid():N}.bmp"));
            GetResourceFile("Code.bmp").CopyTo(secretFile.FullName);
            try
            {
                var secretUri = new Uri(secretFile.FullName);
                byte[] crafted;
                using (var p = new ExcelPackage())
                {
                    var ws = p.Workbook.Worksheets.Add("Sheet1");
                    var pic = ws.Drawings.AddPicture("LinkedPicture", GetResourceFile("Code.bmp"), PictureLocation.Link);
                    //Point the link at a file outside the package, as a crafted workbook would.
                    pic.LinkedImageRel.TargetUri = secretUri;
                    crafted = p.GetAsByteArray();
                }

                byte[] resaved;
                using (var p = new ExcelPackage(new MemoryStream(crafted)))
                {
                    var pic = (ExcelPicture)p.Workbook.Worksheets[0].Drawings[0];
                    Assert.AreEqual(PictureLocation.Link, pic.LocationType & PictureLocation.Link);
                    Assert.IsNull(pic.Image.ImageBytes, "The linked file was read when the package was loaded.");
                    Assert.AreEqual(secretUri, pic.LinkedImageRel.TargetUri);
                    resaved = p.GetAsByteArray();
                }

                //The link must be preserved when the package is saved again.
                using (var p = new ExcelPackage(new MemoryStream(resaved)))
                {
                    var pic = (ExcelPicture)p.Workbook.Worksheets[0].Drawings[0];
                    Assert.AreEqual(PictureLocation.Link, pic.LocationType & PictureLocation.Link);
                    Assert.AreEqual(secretUri, pic.LinkedImageRel.TargetUri);
                    Assert.IsNull(pic.Image.ImageBytes);
                }
            }
            finally
            {
                secretFile.Delete();
            }
        }
    }
}
