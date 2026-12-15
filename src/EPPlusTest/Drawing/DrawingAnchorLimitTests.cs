using System;
using System.IO;
using System.Threading.Tasks;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;

namespace EPPlusTest.Drawing
{
    /// <summary>
    /// Drawing anchor column/row indexes are read from the file and must be clamped to the worksheet limits,
    /// as the drawing position calculation iterates over every column and row up to the anchor.
    /// </summary>
    [TestClass]
    public class DrawingAnchorLimitTests : TestBase
    {
        static readonly TimeSpan LoadTimeout = TimeSpan.FromSeconds(30);

        [TestMethod]
        public void ShouldClampHugeAnchorIndexesOnLoad()
        {
            var crafted = CreateWorkbookWithAnchor(int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue);

            var shape = LoadFirstDrawing(crafted);

            Assert.AreEqual(ExcelPackage.MaxColumns - 1, shape.From.Column);
            Assert.AreEqual(ExcelPackage.MaxRows - 1, shape.From.Row);
            Assert.AreEqual(ExcelPackage.MaxColumns - 1, shape.To.Column);
            Assert.AreEqual(ExcelPackage.MaxRows - 1, shape.To.Row);
        }

        [TestMethod]
        public void ShouldClampHugeToColumnOnLoad()
        {
            //The reported proof of concept: only the "to" column is set to a huge value.
            var crafted = CreateWorkbookWithAnchor(0, 0, int.MaxValue - 1, 5);

            var shape = LoadFirstDrawing(crafted);

            Assert.AreEqual(0, shape.From.Column);
            Assert.AreEqual(ExcelPackage.MaxColumns - 1, shape.To.Column);
            Assert.AreEqual(5, shape.To.Row);
        }

        [TestMethod]
        public void ShouldClampNegativeAnchorIndexesOnLoad()
        {
            var crafted = CreateWorkbookWithAnchor(-5, -5, int.MinValue, int.MinValue);

            var shape = LoadFirstDrawing(crafted);

            Assert.AreEqual(0, shape.From.Column);
            Assert.AreEqual(0, shape.From.Row);
            Assert.AreEqual(0, shape.To.Column);
            Assert.AreEqual(0, shape.To.Row);
        }

        [TestMethod]
        public void ShouldKeepValidAnchorIndexesOnLoad()
        {
            var crafted = CreateWorkbookWithAnchor(2, 3, 7, 11);

            var shape = LoadFirstDrawing(crafted);

            Assert.AreEqual(2, shape.From.Column);
            Assert.AreEqual(3, shape.From.Row);
            Assert.AreEqual(7, shape.To.Column);
            Assert.AreEqual(11, shape.To.Row);
        }

        [DataTestMethod]
        [DataRow(-2_000_000_000)]
        [DataRow(int.MinValue)]
        [DataRow(int.MaxValue)]
        public void ShouldNotLoopOutsideWorksheetWhenAnchorIsSetFromApi(int value)
        {
            //The public setters are not clamped, but the position calculation they trigger must stay within the worksheet limits.
            var task = Task.Run(() =>
            {
                using (var p = new ExcelPackage())
                {
                    var ws = p.Workbook.Worksheets.Add("Sheet1");
                    var shape = ws.Drawings.AddShape("Shape1", eShapeStyle.Rect);
                    shape.SetPosition(0, 0, 0, 0);
                    shape.SetSize(100, 100);

                    shape.From.Row = value;
                    shape.From.Column = value;
                    shape.To.Row = value;
                    shape.To.Column = value;
                }
            });

            Assert.IsTrue(task.Wait(LoadTimeout), $"Setting the anchor to {value} did not complete within {LoadTimeout.TotalSeconds} seconds.");
        }

        private static byte[] CreateWorkbookWithAnchor(int fromCol, int fromRow, int toCol, int toRow)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var shape = ws.Drawings.AddShape("Shape1", eShapeStyle.Rect);
                shape.SetPosition(0, 0, 0, 0);
                shape.SetSize(100, 100);

                //Write the raw values to the anchor without going through the setters, so they end up in the saved xml as-is.
                shape.From._column = fromCol;
                shape.From._row = fromRow;
                shape.To._column = toCol;
                shape.To._row = toRow;

                return p.GetAsByteArray();
            }
        }

        private static ExcelDrawing LoadFirstDrawing(byte[] crafted)
        {
            var task = Task.Run(() =>
            {
                using (var ms = new MemoryStream(crafted))
                using (var p = new ExcelPackage(ms))
                {
                    var ws = p.Workbook.Worksheets[0];
                    Assert.AreEqual(1, ws.Drawings.Count);
                    return ws.Drawings[0];
                }
            });

            Assert.IsTrue(task.Wait(LoadTimeout), $"Loading the drawing did not complete within {LoadTimeout.TotalSeconds} seconds.");
            return task.Result;
        }
    }
}
