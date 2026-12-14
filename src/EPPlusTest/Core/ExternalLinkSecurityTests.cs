using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Packaging;
using System;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace EPPlusTest.Core
{
    /// <summary>
    /// Tests for GHSA-j5x7-g4rr-q465.
    /// Saving a workbook must never open the file an external-workbook link points to,
    /// unless the caller has supplied or loaded the external package explicitly.
    /// </summary>
    [TestClass]
    public class ExternalLinkSecurityTests : TestBase
    {
        const string SecretValue = "SECRET_extlink_8f3a91ee";
        const string ExternalLinkPartName = "/xl/externalLinks/externalLink1.xml";
        string _dir;

        [TestInitialize]
        public void Initialize()
        {
            _dir = Path.Combine(Path.GetTempPath(), "EPPlusExtLinkSec_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_dir);
        }

        [TestCleanup]
        public void Cleanup()
        {
            try { Directory.Delete(_dir, true); } catch { }
        }

        [TestMethod]
        public void SaveShouldNotReadLocalTargetWhenCacheIsEmpty()
        {
            var secret = CreateSecretWorkbook();
            var crafted = CreateCraftedWorkbook(ToFileUri(secret));

            byte[] output;
            using (var p = new ExcelPackage(new MemoryStream(crafted)))
            {
                var ewb = p.Workbook.ExternalLinks[0].As.ExternalWorkbook;
                Assert.AreEqual(0, ewb.CachedWorksheets.Count);

                output = p.GetAsByteArray();

                Assert.IsNull(ewb.Package, "The external package must not be loaded on save.");
                Assert.AreEqual(0, ewb.ErrorLog.Count, "No load should have been attempted on save.");
            }

            var xml = GetExternalLinkXml(output);
            Assert.IsFalse(xml.Contains(SecretValue), "Values from the target workbook must not be written to the saved package.");
            Assert.IsFalse(xml.Contains("Secret"), "Sheet names from the target workbook must not be written to the saved package.");
        }

        [TestMethod]
        public void SaveShouldNotThrowWhenTargetDoesNotExist()
        {
            var missing = Path.Combine(_dir, "DoesNotExist.xlsx");
            var crafted = CreateCraftedWorkbook(ToFileUri(missing));

            using (var p = new ExcelPackage(new MemoryStream(crafted)))
            {
                var output = p.GetAsByteArray();
                Assert.IsTrue(output.Length > 0);
                Assert.AreEqual(0, p.Workbook.ExternalLinks[0].ErrorLog.Count);
            }
        }

        [TestMethod]
        public void SaveShouldNotProbeUncTarget()
        {
            // 192.0.2.1 is TEST-NET-1 (RFC 5737) and is not routable. Before the fix, File.Exists on this path
            // made an SMB attempt on Windows that blocks until the connection times out (typically 20 seconds or more).
            var crafted = CreateCraftedWorkbook("//192.0.2.1/share/x.xlsx");

            byte[] output;
            using (var p = new ExcelPackage(new MemoryStream(crafted)))
            {
                var sw = Stopwatch.StartNew();
                output = p.GetAsByteArray();
                sw.Stop();

                Assert.IsTrue(sw.Elapsed < TimeSpan.FromSeconds(5), $"Save took {sw.Elapsed}. The UNC target was probably accessed.");
                Assert.IsNull(p.Workbook.ExternalLinks[0].As.ExternalWorkbook.Package);
            }
            using (var p = new ExcelPackage(new MemoryStream(output)))
            {
                Assert.AreEqual("//192.0.2.1/share/x.xlsx", p.Workbook.ExternalLinks[0].As.ExternalWorkbook.ExternalLinkUri.OriginalString, "The link target should be preserved.");
            }
        }

        [TestMethod]
        public void LinkWithoutCacheShouldRoundtrip()
        {
            var secret = CreateSecretWorkbook();
            var crafted = CreateCraftedWorkbook(ToFileUri(secret));

            byte[] first, second;
            using (var p = new ExcelPackage(new MemoryStream(crafted)))
            {
                first = p.GetAsByteArray();
            }
            using (var p = new ExcelPackage(new MemoryStream(first)))
            {
                Assert.AreEqual(1, p.Workbook.ExternalLinks.Count);
                Assert.AreEqual(0, p.Workbook.ExternalLinks[0].As.ExternalWorkbook.CachedWorksheets.Count);
                Assert.AreEqual("[1]Secret!A1", p.Workbook.Worksheets[0].Cells["A1"].Formula);
                second = p.GetAsByteArray();
            }

            Assert.IsFalse(GetExternalLinkXml(second).Contains(SecretValue));
        }

        [TestMethod]
        public void AddExternalWorkbookShouldStillUpdateCacheOnSave()
        {
            var secret = CreateSecretWorkbook();
            var file = Path.Combine(_dir, "Added.xlsx");

            using (var p = new ExcelPackage(new FileInfo(file)))
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                p.Workbook.ExternalLinks.AddExternalWorkbook(new FileInfo(secret));
                ws.Cells["A1"].Formula = "[1]Secret!A1";
                p.Save();
            }

            using (var p = new ExcelPackage(new FileInfo(file)))
            {
                var ewb = p.Workbook.ExternalLinks[0].As.ExternalWorkbook;
                Assert.AreEqual(1, ewb.CachedWorksheets.Count);
                Assert.AreEqual(SecretValue, ewb.CachedWorksheets["Secret"].CellValues["A1"].Value);
            }
        }

        [TestMethod]
        public void ExplicitUpdateCacheShouldStillLoadTarget()
        {
            // Explicit opt-in: a caller that calls UpdateCache (or Load/LoadWorkbooks/UpdateCaches) asks EPPlus to follow the link.
            var secret = CreateSecretWorkbook();
            var crafted = CreateCraftedWorkbook(ToFileUri(secret));
            // EPPlus 7.x requires the workbook to have a file when an external workbook is loaded explicitly.
            var craftedFile = new FileInfo(Path.Combine(_dir, "Crafted.xlsx"));
            File.WriteAllBytes(craftedFile.FullName, crafted);

            using (var p = new ExcelPackage(craftedFile))
            {
                var ewb = p.Workbook.ExternalLinks[0].As.ExternalWorkbook;
                Assert.IsTrue(ewb.UpdateCache());
                Assert.IsNotNull(ewb.Package);
                Assert.AreEqual(SecretValue, ewb.CachedWorksheets["Secret"].CellValues["A1"].Value);
            }
        }

        #region Helpers
        private string CreateSecretWorkbook()
        {
            var secret = Path.Combine(_dir, "SecretWorkbook.xlsx");
            using (var p = new ExcelPackage(new FileInfo(secret)))
            {
                var ws = p.Workbook.Worksheets.Add("Secret");
                ws.Cells["A1"].Value = SecretValue;
                ws.Cells["A2"].Value = 1337.42;
                p.Save();
            }
            return secret;
        }

        /// <summary>
        /// Creates a workbook with an external-workbook link that has no cached data (no sheetNames),
        /// and with the link relationship pointing at <paramref name="target"/>. This is the attack artifact from the advisory.
        /// </summary>
        private byte[] CreateCraftedWorkbook(string target)
        {
            // Author a benign workbook with a link, so EPPlus creates the externalLink part and relationship.
            var linked = Path.Combine(_dir, "Linked_" + Guid.NewGuid().ToString("N") + ".xlsx");
            using (var p = new ExcelPackage())
            {
                p.Workbook.Worksheets.Add("Secret").Cells["A1"].Value = "dummy";
                p.SaveAs(new FileInfo(linked));
            }
            var authored = Path.Combine(_dir, "Authored_" + Guid.NewGuid().ToString("N") + ".xlsx");
            using (var p = new ExcelPackage(new FileInfo(authored)))
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                p.Workbook.ExternalLinks.AddExternalWorkbook(new FileInfo(linked));
                ws.Cells["A1"].Formula = "[1]Secret!A1";
                p.Save();
            }

            // Strip the cache and repoint the relationship.
            using (var ms = new MemoryStream(File.ReadAllBytes(authored)))
            {
                var zp = new ZipPackage(ms);
                var part = zp.GetPart(new Uri(ExternalLinkPartName, UriKind.Relative));

                ZipPackageRelationship rel = null;
                foreach (var r in part.GetRelationshipsByType(ExcelPackage.schemaRelationships + "/externalLinkPath"))
                {
                    rel = r;
                    break;
                }
                Assert.IsNotNull(rel, "The authored workbook has no externalLinkPath relationship.");
                rel.TargetUri = new Uri(target, UriKind.RelativeOrAbsolute);

                var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                          "<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                          $"<externalBook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{rel.Id}\"/>" +
                          "</externalLink>";
                var b = Encoding.UTF8.GetBytes(xml);
                var s = part.GetStream(FileMode.Create, FileAccess.ReadWrite);
                s.Write(b, 0, b.Length);

                using (var outStream = new MemoryStream())
                {
                    zp.Save(outStream);
                    return outStream.ToArray();
                }
            }
        }

        private static string ToFileUri(string path)
        {
            return "file:///" + path.Replace('\\', '/');
        }

        private static string GetExternalLinkXml(byte[] package)
        {
            using (var ms = new MemoryStream(package))
            {
                var zp = new ZipPackage(ms);
                var s = zp.GetPart(new Uri(ExternalLinkPartName, UriKind.Relative)).GetStream();
                s.Position = 0;
                return new StreamReader(s, Encoding.UTF8).ReadToEnd();
            }
        }
        #endregion
    }
}
