using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EPPlusTest.FormulaParsing.Excel.Functions.Statistical
{
    [TestClass]
    public class TDistRtTest : TestBase
    {
        [TestMethod]
        public void TDistRtCorrectReuslt()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Test should return same result as excel");
                sheet.Cells["A1"].Formula = "T.DIST.RT(4,8)";
                sheet.Calculate();
                var result = System.Math.Round((double)sheet.Cells["A1"].Value, 9);
                Assert.AreEqual(0.001974886, result);
            }
        }

        [TestMethod]
        public void TDistRtNegativeX()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Test should return same result as excel");
                sheet.Cells["A1"].Formula = "T.DIST.RT(-4.43,3)";
                sheet.Calculate();
                var result = System.Math.Round((double)sheet.Cells["A1"].Value, 9);
                Assert.AreEqual(0.989314562, result);
            }
        }

        [TestMethod]
        public void TDistDegreesOfFreedomLessThanOne()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Test should return error");
                sheet.Cells["A1"].Formula = "T.DIST.RT(-4.43,0.9)";
                sheet.Calculate();
                var result = sheet.Cells["A1"].Value;
                Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Num), result);
            }
        }

        [TestMethod]
        public void TDistRtExample()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Test should return same result as excel");
                sheet.Cells["A1"].Formula = "T.DIST.RT(16.64,3.3)";
                sheet.Calculate();
                var result = System.Math.Round((double)sheet.Cells["A1"].Value, 13);
                Assert.AreEqual(0.0002362451567, result);
            }
        }

        [TestMethod]
        public void TDistRtShouldHaveDoublePrecision()
        {
            // Issue #2643. Expected values are from Excel.
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "T.DIST.RT(1.959999998,60)";
                sheet.Cells["A2"].Formula = "T.DIST.RT(0.5,3)";
                sheet.Cells["A3"].Formula = "T.DIST.RT(2.5,10)";
                sheet.Cells["A4"].Formula = "T.DIST.RT(10,5)";
                sheet.Cells["A5"].Formula = "T.DIST.RT(40,60)";
                sheet.Cells["A6"].Formula = "T.DIST.RT(-1.5,7)";
                sheet.Cells["A7"].Formula = "T.DIST(1.959999998,60,TRUE)";
                sheet.Cells["A8"].Formula = "T.DIST(-25,4,TRUE)";
                sheet.Calculate();
                Assert.AreEqual(0.027322464987960478, System.Convert.ToDouble(sheet.Cells["A1"].Value), System.Math.Abs(0.027322464987960478) * 1E-12);
                Assert.AreEqual(0.32572398242407552, System.Convert.ToDouble(sheet.Cells["A2"].Value), System.Math.Abs(0.32572398242407552) * 1E-12);
                Assert.AreEqual(0.0157234221183044, System.Convert.ToDouble(sheet.Cells["A3"].Value), System.Math.Abs(0.0157234221183044) * 1E-12);
                Assert.AreEqual(8.5473787871481841E-05, System.Convert.ToDouble(sheet.Cells["A4"].Value), System.Math.Abs(8.5473787871481841E-05) * 1E-12);
                Assert.AreEqual(2.8777402433136938E-45, System.Convert.ToDouble(sheet.Cells["A5"].Value), System.Math.Abs(2.8777402433136938E-45) * 1E-12);
                Assert.AreEqual(0.911350756505015, System.Convert.ToDouble(sheet.Cells["A6"].Value), System.Math.Abs(0.911350756505015) * 1E-12);
                Assert.AreEqual(0.97267753501203957, System.Convert.ToDouble(sheet.Cells["A7"].Value), System.Math.Abs(0.97267753501203957) * 1E-12);
                Assert.AreEqual(7.5987628816578654E-06, System.Convert.ToDouble(sheet.Cells["A8"].Value), System.Math.Abs(7.5987628816578654E-06) * 1E-12);
            }
        }
    }
}
