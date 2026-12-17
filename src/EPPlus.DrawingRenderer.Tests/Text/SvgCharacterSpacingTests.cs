using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using System.Globalization;
using System.Text.RegularExpressions;

namespace EPPlus.DrawingRenderer.Tests.Text
{
    /// <summary>
    /// Character spacing (spc) and capitalization (cap) of text runs in svg output: layout includes
    /// them, so the positions of following text and the textLength of the run match what is drawn.
    /// </summary>
    [TestClass]
    public class SvgCharacterSpacingTests
    {
        private const double PointsToPixels = 96D / 72D;

        private static double Px(string value)
        {
            return double.Parse(value, CultureInfo.InvariantCulture);
        }

        /// <summary>The opening tag of the tspan that holds the run text, child tspans included.</summary>
        private static string RunTspan(string svg, string text)
        {
            var m = Regex.Match(svg, "<tspan[^>]*>(?:<tspan[^>]*>)?" + Regex.Escape(text));
            Assert.IsTrue(m.Success, "No tspan for '" + text + "'.");
            return m.Value;
        }

        private static double Attribute(string element, string name)
        {
            var m = Regex.Match(element, name + "=\"([-0-9.]+)(px)?\"");
            Assert.IsTrue(m.Success, "No " + name + " in " + element);
            return Px(m.Groups[1].Value);
        }

        private static string ShapeSvg(System.Action<ExcelDrawingParagraph> addRuns)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var shape = ws.Drawings.AddShape("Shape1", eShapeStyle.Rect);
                shape.SetSize(400, 200);
                var paragraph = shape.TextBody.Paragraphs.Add("Spaced");
                addRuns(paragraph);
                return shape.ToSvg(o => o.EmbedFonts = false);
            }
        }

        [TestMethod]
        public void Spacing_IsWrittenAsLetterSpacing_AndAddedToTextLength()
        {
            var plain = ShapeSvg(para => { });
            var spaced = ShapeSvg(para => para.TextRuns[0].Spacing = 3);

            var spacedRun = RunTspan(spaced, "Spaced");
            StringAssert.Contains(spacedRun, "letter-spacing:4px!important;");
            Assert.IsFalse(RunTspan(plain, "Spaced").Contains("letter-spacing"));

            var extra = Attribute(spacedRun, "textLength") - Attribute(RunTspan(plain, "Spaced"), "textLength");
            Assert.AreEqual(6 * 3 * PointsToPixels, extra, 0.05, "Each of the six characters gets 3 points.");
        }

        [TestMethod]
        public void Spacing_MovesTheFollowingRun()
        {
            var svg = ShapeSvg(para =>
            {
                para.TextRuns[0].Spacing = 5;
                para.TextRuns.Add("Next");
            });

            var first = RunTspan(svg, "Spaced");
            var next = RunTspan(svg, "Next");

            // Layout measured the run with its spacing, so the next run starts where the spaced run ends.
            Assert.AreEqual(Attribute(first, "x") + Attribute(first, "textLength"), Attribute(next, "x"), 0.1);
        }

        [TestMethod]
        public void NegativeSpacing_Condenses()
        {
            var plain = ShapeSvg(para => { });
            var condensed = ShapeSvg(para => para.TextRuns[0].Spacing = -0.5);

            Assert.IsTrue(Attribute(RunTspan(condensed, "Spaced"), "textLength") < Attribute(RunTspan(plain, "Spaced"), "textLength"));
            StringAssert.Contains(RunTspan(condensed, "Spaced"), "letter-spacing:-0.667px!important;");
        }

        [TestMethod]
        public void AllCaps_WritesUpperCase()
        {
            var svg = ShapeSvg(para => para.TextRuns[0].Capitalization = eTextCapsType.All);
            RunTspan(svg, "SPACED");
            Assert.IsFalse(svg.Contains(">Spaced<"));
        }

        [TestMethod]
        public void SmallCaps_WritesReducedCapitals_AndKeepsCapitals()
        {
            var svg = ShapeSvg(para => para.TextRuns[0].Capitalization = eTextCapsType.Small);

            var m = Regex.Match(svg, "(<tspan[^>]*font-size:([0-9.]+)px[^>]*>)S<tspan style=\"font-size:([0-9.]+)px;\">PACED</tspan>");
            Assert.IsTrue(m.Success, "The lowercase letters are not written as reduced capitals.");
            Assert.AreEqual(Px(m.Groups[2].Value) * 0.8, Px(m.Groups[3].Value), 0.02);
        }

        [TestMethod]
        public void SmallCaps_IsNarrowerThanAllCaps_AndWiderThanReducedCaps()
        {
            var small = Attribute(RunTspan(ShapeSvg(para => para.TextRuns[0].Capitalization = eTextCapsType.Small), "S"), "textLength");
            var all = Attribute(RunTspan(ShapeSvg(para => para.TextRuns[0].Capitalization = eTextCapsType.All), "SPACED"), "textLength");

            // Small caps keep the capital S and write the lowercase letters as capitals at 80% size.
            // Compared with lower case the result depends on the font (in Calibri the small caps are narrower), so compare with the capitals only.
            Assert.IsTrue(small < all, "Small caps must be narrower than all caps.");
            Assert.IsTrue(small > all * 0.8, "Small caps must be wider than all caps at 80% size.");
        }

        [TestMethod]
        public void AxisLabels_UseCapitalizationAndSpacingOfTheAxisFont()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "north";
                ws.Cells["A2"].Value = "south";
                ws.Cells["B1"].Value = 1;
                ws.Cells["B2"].Value = 2;
                var chart = ws.Drawings.AddChart("Chart1", eChartType.ColumnClustered);
                chart.Series.Add(ws.Cells["B1:B2"], ws.Cells["A1:A2"]);
                chart.SetSize(500, 300);
                chart.XAxis.Font.Capitalization = eTextCapsType.All;
                chart.XAxis.Font.Spacing = 1.5;

                var svg = chart.ToSvg(o => o.EmbedFonts = false);

                StringAssert.Contains(RunTspan(svg, "NORTH"), "letter-spacing:2px!important;");
                RunTspan(svg, "SOUTH");
                Assert.IsFalse(svg.Contains(">north<"));
            }
        }
    }
}
