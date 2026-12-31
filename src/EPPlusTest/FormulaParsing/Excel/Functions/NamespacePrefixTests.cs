using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class NamespacePrefixTests
    {
        //Functions that Excel saves with the prefix _xlfn. All other functions are saved without a prefix.
        private static readonly string[] _xlfn = new[]
        {
            "ACOT", "ACOTH", "AGGREGATE", "ANCHORARRAY", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST",
            "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL", "BYROW",
            "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST",
            "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COT", "COTH", "COVARIANCE.P",
            "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE", "EXPAND",
            "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.LINEAR",
            "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS",
            "IMAGE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOMITTED",
            "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST", "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT",
            "MODE.SNGL", "MUNIT", "NEGBINOM.DIST", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE",
            "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA",
            "PHI", "PIVOTBY", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG", "RANK.EQ", "REDUCE",
            "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH", "SEQUENCE", "SHEET", "SINGLE", "SKEW.P",
            "SORTBY", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE",
            "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "TRIMRANGE", "UNICHAR", "UNICODE", "UNIQUE",
            "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK", "WEIBULL.DIST", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "XOR",
            "Z.TEST", "_TRO_ALL", "_TRO_LEADING", "_TRO_TRAILING"
        };

        private static readonly string[] _xlws = new[] { "FILTER", "SORT" };

        [TestMethod]
        public void AllFunctionsShouldHaveTheSamePrefixAsInExcel()
        {
            using (var package = new ExcelPackage())
            {
                var repository = package.Workbook.FormulaParser.ParsingContext.Configuration.FunctionRepository;
                var differences = new List<string>();
                foreach (var name in repository.FunctionNames.Select(x => x.ToUpperInvariant()))
                {
                    var expected = _xlws.Contains(name) ? "_xlfn._xlws." : _xlfn.Contains(name) ? "_xlfn." : string.Empty;
                    if (!repository.NamespaceFunctions.TryGetValue(name, out string actual)) actual = string.Empty;
                    if (actual != expected) differences.Add($"{name}: expected '{expected}', actual '{actual}'");
                }
                Assert.AreEqual(0, differences.Count, string.Join(Environment.NewLine, differences));
            }
        }

        [TestMethod]
        [DataRow("BASE(255,16)", "_xlfn.BASE(255,16)")]
        [DataRow("ISFORMULA(B1)", "_xlfn.ISFORMULA(B1)")]
        [DataRow("VALUETOTEXT(B1)", "_xlfn.VALUETOTEXT(B1)")]
        [DataRow("STDEV.P(B1:B3)", "_xlfn.STDEV.P(B1:B3)")]
        [DataRow("T.TEST(B1:B3,C1:C3,2,1)", "_xlfn.T.TEST(B1:B3,C1:C3,2,1)")]
        [DataRow("NORM.DIST(1,2,3,TRUE)", "_xlfn.NORM.DIST(1,2,3,TRUE)")]
        [DataRow("STDEVP(B1:B3)", "STDEVP(B1:B3)")]
        [DataRow("TTEST(B1:B3,C1:C3,2,1)", "TTEST(B1:B3,C1:C3,2,1)")]
        [DataRow("NORMDIST(1,2,3,TRUE)", "NORMDIST(1,2,3,TRUE)")]
        [DataRow("CONFIDENCE(0.05,1,10)", "CONFIDENCE(0.05,1,10)")]
        [DataRow("WORKDAY.INTL(1,1)", "WORKDAY.INTL(1,1)")]
        public void ShouldSaveFormulaAsExcel(string formula, string expected)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Formula = formula;
                using (var stream = new MemoryStream())
                {
                    package.SaveAs(stream);
                    stream.Position = 0;
                    using (var saved = new ExcelPackage(stream))
                    {
                        var part = saved.ZipPackage.GetPart(new Uri("/xl/worksheets/sheet1.xml", UriKind.Relative));
                        using (var reader = new StreamReader(part.GetStream()))
                        {
                            StringAssert.Contains(reader.ReadToEnd(), "<f>" + expected + "</f>");
                        }
                    }
                }
            }
        }

        [TestMethod]
        [DataRow("_xlfn.NORMDIST(1,2,3,TRUE)", "NORMDIST(1,2,3,TRUE)")]
        public void ShouldCalculateFormulaSavedWithPrefixByEarlierVersions(string formula, string withoutPrefix)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Formula = formula;
                sheet.Cells["A2"].Formula = withoutPrefix;
                sheet.Calculate();
                Assert.IsInstanceOfType<double>(sheet.Cells["A1"].Value);
                Assert.AreEqual(sheet.Cells["A2"].Value, sheet.Cells["A1"].Value);
            }
        }
    }
}
