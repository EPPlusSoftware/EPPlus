using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using System.Globalization;
using System.Text.RegularExpressions;

namespace EPPlus.DrawingRenderer.Tests.Text
{
    /// <summary>
    /// Units of the text attributes in svg output: the sub- and superscript offset and the default font
    /// size of a group, which are both written in pixels.
    /// </summary>
    [TestClass]
    public class SvgTextAttributeTests
    {
        private static double Px(string value)
        {
            return double.Parse(value, CultureInfo.InvariantCulture);
        }

        private static string RunTspan(string svg, string text)
        {
            var m = Regex.Match(svg, "<tspan[^>]*>" + Regex.Escape(text) + "</tspan>");
            Assert.IsTrue(m.Success, "No tspan for '" + text + "'.");
            return m.Value;
        }

        private static double FontSizePx(string element)
        {
            var m = Regex.Match(element, "font-size[:=]\"?([-0-9.]+)px");
            Assert.IsTrue(m.Success, "No font-size in " + element);
            return Px(m.Groups[1].Value);
        }

        [TestMethod]
        [DataRow(30D)]
        [DataRow(-25D)]
        public void SubAndSuperscript_OffsetIsBaselinePercentOfTheFontSizeInPixels(double baseline)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var shape = ws.Drawings.AddShape("Shape1", eShapeStyle.Rect);
                shape.SetSize(300, 200);
                shape.TextBody.Paragraphs.Add("Base");
                shape.TextBody.Paragraphs.Add("x2").TextRuns[0].Baseline = baseline;

                var svg = shape.ToSvg(o => o.EmbedFonts = false);
                var tspan = RunTspan(svg, "x2");

                var dy = Regex.Match(tspan, "dy=\"([-0-9.]+)px\"");
                Assert.IsTrue(dy.Success, "No dy on the sub/superscript run.");

                // The font-size of the run is in pixels already; the offset must not be converted again.
                var expected = -FontSizePx(tspan) * baseline / 100D;
                Assert.AreEqual(expected, Px(dy.Groups[1].Value), 0.02);
            }
        }

        [TestMethod]
        public void Group_DefaultFontSize_IsInPixels()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var shape = ws.Drawings.AddShape("Shape1", eShapeStyle.Rect);
                shape.SetSize(300, 200);
                // The run has no size of its own, so it has the size of the shape's default font.
                shape.Text = "Hello";

                var svg = shape.ToSvg(o => o.EmbedFonts = false);

                var group = Regex.Match(svg, "<g[^>]*font-size=\"[-0-9.]+px\"[^>]*>");
                Assert.IsTrue(group.Success, "No group with a default font size.");
                Assert.AreEqual(FontSizePx(RunTspan(svg, "Hello")), FontSizePx(group.Value), 0.01);
            }
        }
    }
}
