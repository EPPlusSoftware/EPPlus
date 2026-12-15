using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using System.Xml;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Tests for ExcelChartTrendline.DisplayEquation and DisplayRSquaredValue.
    /// Regression tests for two bugs:
    /// - setting a property to true removed its element, so it read back false and no label was drawn
    /// - setting it to false only removed the val attribute, leaving an empty element that reads back true
    /// The R squared getter also checked the equation's element.
    /// </summary>
    [TestClass]
    public class TrendlineDisplayPropertiesTests : TestBase
    {
        const string DispEq = "c:dispEq";
        const string DispRSqr = "c:dispRSqr";

        #region Helpers
        private static ExcelPackage CreatePackage(out ExcelChartTrendline trendline)
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            for (int i = 0; i < 4; i++)
            {
                ws.Cells[i + 2, 1].Value = "Cat" + i;
                ws.Cells[i + 2, 2].Value = (i + 1) * 2 + 1;
            }
            var chart = ws.Drawings.AddBarChart("Chart1", eBarChartType.ColumnClustered);
            chart.SetSize(600, 400);
            chart.Series.Add("Sheet1!B2:B5", "Sheet1!A2:A5");
            chart.Legend.Remove();
            trendline = chart.Series[0].TrendLines.Add(eTrendLine.Linear);
            return package;
        }

        private static XmlElement? GetElement(ExcelChartTrendline trendline, string name)
        {
            return trendline.TopNode.SelectSingleNode(name, trendline.NameSpaceManager) as XmlElement;
        }

        private static void SetProperty(ExcelChartTrendline trendline, string element, bool value)
        {
            if (element == DispEq) trendline.DisplayEquation = value;
            else trendline.DisplayRSquaredValue = value;
        }

        private static bool GetProperty(ExcelChartTrendline trendline, string element)
        {
            return element == DispEq ? trendline.DisplayEquation : trendline.DisplayRSquaredValue;
        }

        private static ExcelChartTrendline Reload(ExcelPackage package, out ExcelPackage reloaded)
        {
            reloaded = new ExcelPackage(new MemoryStream(package.GetAsByteArray()));
            var chart = (ExcelBarChart)reloaded.Workbook.Worksheets[0].Drawings[0];
            return chart.Series[0].TrendLines[0];
        }
        #endregion

        [TestMethod]
        public void NewTrendline_DisplaysNeitherEquationNorRSquared()
        {
            using (var p = CreatePackage(out var trendline))
            {
                Assert.IsFalse(trendline.DisplayEquation);
                Assert.IsFalse(trendline.DisplayRSquaredValue);
                Assert.IsNull(GetElement(trendline, DispEq));
                Assert.IsNull(GetElement(trendline, DispRSqr));
            }
        }

        [TestMethod]
        [DataRow(DispEq)]
        [DataRow(DispRSqr)]
        public void SetTrue_ReadsTrue_AndWritesValOne(string element)
        {
            using (var p = CreatePackage(out var trendline))
            {
                SetProperty(trendline, element, true);

                Assert.IsTrue(GetProperty(trendline, element));
                var node = GetElement(trendline, element);
                Assert.IsNotNull(node, $"{element} should be written when set to true.");
                Assert.AreEqual("1", node!.GetAttribute("val"));
            }
        }

        [TestMethod]
        [DataRow(DispEq)]
        [DataRow(DispRSqr)]
        public void SetTrueThenFalse_ReadsFalse(string element)
        {
            using (var p = CreatePackage(out var trendline))
            {
                SetProperty(trendline, element, true);
                SetProperty(trendline, element, false);

                Assert.IsFalse(GetProperty(trendline, element), "The property must be possible to turn off again.");
                var node = GetElement(trendline, element);
                //An element without val means true (CT_Boolean), so false must not leave one behind.
                Assert.IsFalse(node != null && node.HasAttribute("val") == false,
                    $"Setting false left an empty {element} element, which means true.");
            }
        }

        [TestMethod]
        [DataRow(DispEq)]
        [DataRow(DispRSqr)]
        public void Toggle_ReadsBackEveryValue(string element)
        {
            using (var p = CreatePackage(out var trendline))
            {
                foreach (var value in new[] { true, false, true, false, false, true })
                {
                    SetProperty(trendline, element, value);
                    Assert.AreEqual(value, GetProperty(trendline, element), $"{element} after setting {value}");
                }
            }
        }

        [TestMethod]
        public void Properties_AreIndependent()
        {
            using (var p = CreatePackage(out var trendline))
            {
                trendline.DisplayEquation = true;
                Assert.IsTrue(trendline.DisplayEquation);
                Assert.IsFalse(trendline.DisplayRSquaredValue, "Setting the equation must not turn on R squared.");

                trendline.DisplayEquation = false;
                trendline.DisplayRSquaredValue = true;
                Assert.IsFalse(trendline.DisplayEquation, "Setting R squared must not turn on the equation.");
                Assert.IsTrue(trendline.DisplayRSquaredValue, "R squared must not depend on the equation element.");
            }
        }

        [TestMethod]
        [DataRow(DispEq)]
        [DataRow(DispRSqr)]
        public void EmptyElement_ReadsTrue(string element)
        {
            //In OOXML an element without val is true. Files from other producers can contain this.
            using (var p = CreatePackage(out var trendline))
            {
                var node = trendline.TopNode.OwnerDocument!.CreateElement("c", element.Substring(2), ExcelPackage.schemaChart);
                trendline.TopNode.AppendChild(node);

                Assert.IsTrue(GetProperty(trendline, element));
            }
        }

        [TestMethod]
        public void Elements_AreWrittenInSchemaOrder()
        {
            using (var p = CreatePackage(out var trendline))
            {
                //Set in the opposite order of the schema.
                trendline.DisplayEquation = true;
                trendline.DisplayRSquaredValue = true;

                var names = trendline.TopNode.ChildNodes.OfType<XmlElement>().Select(e => e.LocalName).ToList();
                var rSqr = names.IndexOf("dispRSqr");
                var eq = names.IndexOf("dispEq");
                var lbl = names.IndexOf("trendlineLbl");
                Assert.IsTrue(rSqr >= 0 && eq >= 0 && lbl >= 0, "Elements missing: " + string.Join(", ", names));
                Assert.IsTrue(rSqr < eq && eq < lbl, "Expected dispRSqr, dispEq, trendlineLbl in that order, got: " + string.Join(", ", names));
            }
        }

        [TestMethod]
        [DataRow(true, false)]
        [DataRow(false, true)]
        [DataRow(true, true)]
        [DataRow(false, false)]
        public void Values_SurviveSaveAndLoad(bool equation, bool rSquared)
        {
            using (var p = CreatePackage(out var trendline))
            {
                //Turn both on first, so false values are written over true ones.
                trendline.DisplayEquation = true;
                trendline.DisplayRSquaredValue = true;
                trendline.DisplayEquation = equation;
                trendline.DisplayRSquaredValue = rSquared;

                var loaded = Reload(p, out var reloaded);
                using (reloaded)
                {
                    Assert.AreEqual(equation, loaded.DisplayEquation);
                    Assert.AreEqual(rSquared, loaded.DisplayRSquaredValue);
                }
            }
        }

        [TestMethod]
        public void Svg_LabelIsRemoved_WhenTurnedOffAgain()
        {
            using (var p = CreatePackage(out var trendline))
            {
                trendline.DisplayEquation = true;
                trendline.DisplayRSquaredValue = true;
                trendline.DisplayEquation = false;
                trendline.DisplayRSquaredValue = false;

                var svg = ((ExcelChart)p.Workbook.Worksheets[0].Drawings[0]).ToSvg();

                Assert.IsFalse(svg.Contains("y = "), "The equation was rendered after it was turned off.");
                Assert.IsFalse(svg.Contains("R² = ") || svg.Contains("R&#178; = "), "R squared was rendered after it was turned off.");
                Assert.IsFalse(svg.Contains("data-name=\"Textbox_Group\""), "A trendline label was rendered after both values were turned off.");
            }
        }

        [TestMethod]
        public void Svg_ShowsOnlyRSquared_WhenOnlyRSquaredIsOn()
        {
            using (var p = CreatePackage(out var trendline))
            {
                trendline.DisplayRSquaredValue = true;

                var svg = ((ExcelChart)p.Workbook.Worksheets[0].Drawings[0]).ToSvg();

                Assert.IsFalse(svg.Contains("y = "), "The equation should not be rendered.");
                Assert.AreEqual(1, CountOf(svg, "R² = ") + CountOf(svg, "R&#178; = "), "R squared should be rendered once.");
            }
        }

        private static int CountOf(string s, string value)
        {
            int count = 0, ix = 0;
            while ((ix = s.IndexOf(value, ix, StringComparison.Ordinal)) >= 0)
            {
                count++;
                ix += value.Length;
            }
            return count;
        }
    }
}
