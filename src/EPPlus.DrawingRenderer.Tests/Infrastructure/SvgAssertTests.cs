/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/12/2026         EPPlus Software AB           Svg output validation for tests
 *************************************************************************************************/
namespace EPPlus.DrawingRenderer.Tests
{
    /// <summary>
    /// Tests of <see cref="SvgAssert"/> itself, on hand-written svgs, so a check that never fails is noticed.
    /// </summary>
    [TestClass]
    public class SvgAssertTests
    {
        const string Head = "<svg width=\"200\" height=\"100\" xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" viewBox=\"0 0 200 100\">";
        const string Tail = "</svg>";

        static string Svg(string body) => Head + body + Tail;

        static void AssertFails(string svg, string expectedInMessage)
        {
            var ex = Assert.ThrowsExactly<AssertFailedException>(() => SvgAssert.IsValid(svg, "test"));
            StringAssert.Contains(ex.Message, expectedInMessage);
        }

        [TestMethod]
        public void Valid_SvgFromRenderer_Passes()
        {
            var svg = "<!-- License notice -->" + Svg(
                "<defs><linearGradient id=\"e1_g0\" gradientTransform=\"rotate(90 0.5 0.5)\"><stop offset=\"0\" stop-color=\"#1E5A3F\"/><stop offset=\"100%\" stop-color=\"red\"/></linearGradient>" +
                "<clipPath id=\"e1_c0\"><rect x=\"-10%\" y=\"-1.5\" width=\"120%\" height=\"100.25\"/></clipPath></defs>" +
                "<g transform=\"translate(10.5,-3) scale(1.25)\" clip-path=\"url(#e1_c0)\">" +
                "<path d=\"M0,0L10.5-5.25C1 2 3 4 5 6a5,5 0 0,1 10,10Z\" fill=\"url('#e1_g0')\" stroke-width=\"1.333\" stroke-dasharray=\"4 2\"/>" +
                "<polyline points=\"0,0 10,10 20,5\"/><use xlink:href=\"#e1_c0\"/>" +
                "<text x=\"1 2 3\" font-size=\"14.667px\" style=\"font-family:'Calibri', sans-serif;\">NaN is fine in text</text></g>");
            var doc = SvgAssert.IsValid(svg);
            Assert.AreEqual(200d, SvgAssert.GetViewBox(doc).Width);
        }

        [TestMethod]
        public void Malformed_Fails()
        {
            AssertFails(Svg("<g><rect width=\"1\" height=\"1\"></g>"), "not well-formed");
        }

        [TestMethod]
        public void UnknownEntity_Fails()
        {
            AssertFails(Svg("<text>a&nbsp;b</text>"), "not well-formed");
        }

        [TestMethod]
        public void WrongRoot_Fails()
        {
            var ex = Assert.ThrowsExactly<AssertFailedException>(() => SvgAssert.IsValid("<svg viewBox=\"0 0 1 1\"/>"));
            StringAssert.Contains(ex.Message, "svg namespace");
        }

        [TestMethod]
        public void MissingViewBox_Fails()
        {
            AssertFails("<svg xmlns=\"http://www.w3.org/2000/svg\"/>", "no viewBox");
        }

        [TestMethod]
        public void EmptyViewBox_Fails()
        {
            AssertFails("<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 0 100\"/>", "no area");
        }

        [TestMethod]
        public void NaNInPath_Fails()
        {
            AssertFails(Svg("<path d=\"M0,0L NaN,5\"/>"), "NaN");
        }

        [TestMethod]
        public void NaNAfterPathCommand_IsReportedAsNaN()
        {
            AssertFails(Svg("<path d=\"M1 2LNaN NaNA5 5 0 0 1 NaN 3Z\"/>"), "invalid numbers: NaN NaN NaN");
        }

        [TestMethod]
        public void InfinityInWidth_Fails()
        {
            AssertFails(Svg("<rect width=\"Infinity\" height=\"1\"/>"), "Infinity");
        }

        [TestMethod]
        public void ExponentInPath_Fails()
        {
            AssertFails(Svg("<path d=\"M0,0L1E-05,5\"/>"), "1E-05");
        }

        [TestMethod]
        public void ExponentInTransform_Fails()
        {
            AssertFails(Svg("<g transform=\"translate(2.5E+20 0)\"/>"), "2.5E+20");
        }

        [TestMethod]
        public void DecimalCommaInSingleNumber_Fails()
        {
            AssertFails(Svg("<rect width=\"12,5\" height=\"1\"/>"), "12,5");
        }

        [TestMethod]
        public void UnicodeMinus_Fails()
        {
            // .NET on ICU writes U+2212 as the negative sign for sv-SE.
            AssertFails(Svg("<rect x1=\"\u22125\"/>"), "x1=");
        }

        [TestMethod]
        public void NaNInStyle_Fails()
        {
            AssertFails(Svg("<text style=\"font-size:NaNpx\">a</text>"), "NaN");
        }

        [TestMethod]
        public void DuplicateIds_Fail()
        {
            AssertFails(Svg("<g id=\"a\"/><g id=\"a\"/>"), "Duplicate ids: 'a' x2");
        }

        [TestMethod]
        public void MissingUrlReference_Fails()
        {
            AssertFails(Svg("<rect width=\"1\" height=\"1\" fill=\"url(#nothere)\"/>"), "nothere");
        }

        [TestMethod]
        public void MissingHrefReference_Fails()
        {
            AssertFails(Svg("<use xlink:href=\"#nothere\"/>"), "nothere");
        }

        [TestMethod]
        public void MissingReferenceInStyleElement_Fails()
        {
            AssertFails(Svg("<style>.a{filter:url(#nothere)}</style>"), "nothere");
        }

        [TestMethod]
        public void CoordinatesWithin_FailsOnLargeValue()
        {
            var doc = SvgAssert.IsValid(Svg("<path d=\"M0,0L50000,5\"/>"));
            SvgAssert.CoordinatesWithin(doc, 100000);
            var ex = Assert.ThrowsExactly<AssertFailedException>(() => SvgAssert.CoordinatesWithin(doc, 1000));
            StringAssert.Contains(ex.Message, "50000");
        }

        [TestMethod]
        public void AreIdentical_ReportsPosition()
        {
            SvgAssert.AreIdentical("<svg x=\"1.5\"/>", "<svg x=\"1.5\"/>");
            var ex = Assert.ThrowsExactly<AssertFailedException>(() => SvgAssert.AreIdentical("<svg x=\"1.5\"/>", "<svg x=\"1,5\"/>"));
            StringAssert.Contains(ex.Message, "position 9");
        }
    }
}
