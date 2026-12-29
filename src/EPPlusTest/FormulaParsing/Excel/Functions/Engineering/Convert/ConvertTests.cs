using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.ExcelUtilities;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EPPlusTest.FormulaParsing.Excel.Functions.Engineering.Convert
{
    [TestClass]
    public class ConvertTests
    {
        private ExcelPackage _package;
        private EpplusExcelDataProvider _provider;
        private ParsingContext _parsingContext;
        private ExcelWorksheet _worksheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _provider = new EpplusExcelDataProvider(_package);
            _parsingContext = ParsingContext.Create();
            //_parsingContext.Scopes.NewScope(FormulaRangeAddress.Empty);
            _worksheet = _package.Workbook.Worksheets.Add("testsheet");
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        [TestMethod]
        public void Bin2Dec_Tests()
        {
            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "BIN2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(2, _worksheet.Cells["A2"].Value, "10 was not 2");

            _worksheet.Cells["A1"].Value = "11";
            _worksheet.Cells["A2"].Formula = "BIN2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(3, _worksheet.Cells["A2"].Value, "11 was not 3");

            _worksheet.Cells["A1"].Value = "0000000010";
            _worksheet.Cells["A2"].Formula = "BIN2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(2, _worksheet.Cells["A2"].Value, "0000000010 was not 2");

            _worksheet.Cells["A1"].Value = "1111111110";
            _worksheet.Cells["A2"].Formula = "BIN2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(-2, _worksheet.Cells["A2"].Value, "1111111110 was not -2");

            _worksheet.Cells["A1"].Value = 110;
            _worksheet.Cells["A2"].Formula = "BIN2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(6, _worksheet.Cells["A2"].Value, "110 was not 6");

            _worksheet.Cells["A1"].Value = 1110000110;
            _worksheet.Cells["A2"].Formula = "BIN2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(-122, _worksheet.Cells["A2"].Value, "110 was not 6");
        }

        [TestMethod]
        public void Bin2Hex_Tests()
        {
            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "BIN2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("2", _worksheet.Cells["A2"].Value, "10 was not 2");

            _worksheet.Cells["A1"].Value = "0000000001";
            _worksheet.Cells["A2"].Formula = "BIN2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1", _worksheet.Cells["A2"].Value, "0000000001 was not 1 but " + _worksheet.Cells["A2"].Value);

            _worksheet.Cells["A1"].Value = "1111111110";
            _worksheet.Cells["A2"].Formula = "BIN2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("FFFFFFFFFE", _worksheet.Cells["A2"].Value, "1111111110 was not FFFFFFFFFE but " + _worksheet.Cells["A2"].Value);

            _worksheet.Cells["A1"].Value = "11101";
            _worksheet.Cells["A2"].Formula = "BIN2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1D", _worksheet.Cells["A2"].Value, "11101 was not 1D but " + _worksheet.Cells["A2"].Value);

            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "BIN2HEX(A1,10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000002", _worksheet.Cells["A2"].Value, "10 (padded with 10) was not 0000000002 but " + _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void Bin2Oct_Tests()
        {
            _worksheet.Cells["A1"].Value = "101";
            _worksheet.Cells["A2"].Formula = "BIN2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("5", _worksheet.Cells["A2"].Value, "101 was not 5");

            _worksheet.Cells["A1"].Value = "0000000001";
            _worksheet.Cells["A2"].Formula = "BIN2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1", _worksheet.Cells["A2"].Value, "0000000001 was not 1");

            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "BIN2OCT(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000002", _worksheet.Cells["A2"].Value, "10 was not 0000000002");

            _worksheet.Cells["A1"].Value = "1111111110";
            _worksheet.Cells["A2"].Formula = "BIN2OCT(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("7777777776", _worksheet.Cells["A2"].Value, "1111111110 was not 7777777776");

            _worksheet.Cells["A1"].Value = "1110";
            _worksheet.Cells["A2"].Formula = "BIN2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("16", _worksheet.Cells["A2"].Value, "1110 was not 16");
        }

        [TestMethod]
        public void Dec2Bin_Tests()
        {
            _worksheet.Cells["A1"].Value = "2";
            _worksheet.Cells["A2"].Formula = "DEC2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("10", _worksheet.Cells["A2"].Value, "2 was not 10");

            _worksheet.Cells["A1"].Value = "3";
            _worksheet.Cells["A2"].Formula = "DEC2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("11", _worksheet.Cells["A2"].Value, "3 was not 11");

            _worksheet.Cells["A1"].Value = "2";
            _worksheet.Cells["A2"].Formula = "DEC2BIN(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000010", _worksheet.Cells["A2"].Value, "2 (padded with 10) was not 0000000010");

            _worksheet.Cells["A1"].Value = "-2";
            _worksheet.Cells["A2"].Formula = "DEC2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1111111110", _worksheet.Cells["A2"].Value, "-2 was not 1111111110");

            _worksheet.Cells["A1"].Value = "6";
            _worksheet.Cells["A2"].Formula = "DEC2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("110", _worksheet.Cells["A2"].Value, "6 was not 110");

            _worksheet.Cells["A1"].Value = 6.99;
            _worksheet.Cells["A2"].Formula = "DEC2BIN(A1, 4.99)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0110", _worksheet.Cells["A2"].Value, "6.99 was not 0110");
        }

        [TestMethod]
        public void Dec2Hex_Tests()
        {
            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "DEC2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("A", _worksheet.Cells["A2"].Value, "10 was not A");

            _worksheet.Cells["A1"].Value = "31";
            _worksheet.Cells["A2"].Formula = "DEC2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1F", _worksheet.Cells["A2"].Value, "31 was not 1F");

            _worksheet.Cells["A1"].Value = "16";
            _worksheet.Cells["A2"].Formula = "DEC2HEX(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000010", _worksheet.Cells["A2"].Value, "16 was not 0000000010");

            _worksheet.Cells["A1"].Value = "-16";
            _worksheet.Cells["A2"].Formula = "DEC2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("FFFFFFFFF0", _worksheet.Cells["A2"].Value, "-16 was not FFFFFFFFF0");

            _worksheet.Cells["A1"].Value = "273";
            _worksheet.Cells["A2"].Formula = "DEC2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("111", _worksheet.Cells["A2"].Value, "273 was not 111");

            _worksheet.Cells["A1"].Value = 30.99;
            _worksheet.Cells["A2"].Formula = "DEC2HEX(A1,3.99)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("01E", _worksheet.Cells["A2"].Value, "30.99 was not 01E");
        }

        [TestMethod]
        public void Dec2Oct_Tests()
        {
            _worksheet.Cells["A1"].Value = 8;
            _worksheet.Cells["A2"].Formula = "DEC2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("10", _worksheet.Cells["A2"].Value, "8 was not 10");

            _worksheet.Cells["A1"].Value = 18;
            _worksheet.Cells["A2"].Formula = "DEC2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("22", _worksheet.Cells["A2"].Value, "18 was not 22");

            _worksheet.Cells["A1"].Value = 8;
            _worksheet.Cells["A2"].Formula = "DEC2OCT(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000010", _worksheet.Cells["A2"].Value, "8 was not 0000000010");

            _worksheet.Cells["A1"].Value = -8;
            _worksheet.Cells["A2"].Formula = "DEC2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("7777777770", _worksheet.Cells["A2"].Value, "-8 was not 7777777770");

            _worksheet.Cells["A1"].Value = 237;
            _worksheet.Cells["A2"].Formula = "DEC2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("355", _worksheet.Cells["A2"].Value, "237 was not 355");

            _worksheet.Cells["A1"].Value = 18.99;
            _worksheet.Cells["A2"].Formula = "DEC2OCT(A1,3.99)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("022", _worksheet.Cells["A2"].Value, "18.99 was not 022");
        }

        [TestMethod]
        public void Hex2Bin_Tests()
        {
            _worksheet.Cells["A1"].Value = "2";
            _worksheet.Cells["A2"].Formula = "HEX2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("10", _worksheet.Cells["A2"].Value, "2 was not 10");

            _worksheet.Cells["A1"].Value = "0000000001";
            _worksheet.Cells["A2"].Formula = "HEX2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1", _worksheet.Cells["A2"].Value, "0000000001 was not 1");

            _worksheet.Cells["A1"].Value = "2";
            _worksheet.Cells["A2"].Formula = "HEX2BIN(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000010", _worksheet.Cells["A2"].Value, "2 was not 0000000010");

            _worksheet.Cells["A1"].Value = "FFFFFFFF9C";
            _worksheet.Cells["A2"].Formula = "HEX2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1110011100", _worksheet.Cells["A2"].Value, "FFFFFFFF9C was not 1110011100");

            _worksheet.Cells["A1"].Value = "F0";
            _worksheet.Cells["A2"].Formula = "HEX2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("11110000", _worksheet.Cells["A2"].Value, "F0 was not 11110000");

            _worksheet.Cells["A1"].Value = "1D";
            _worksheet.Cells["A2"].Formula = "HEX2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("11101", _worksheet.Cells["A2"].Value, "1D was not 11101");
        }
        [TestMethod]
        public void Hex2Dec_Tests()
        {
            _worksheet.Cells["A1"].Value = "A";
            _worksheet.Cells["A2"].Formula = "HEX2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(10d, _worksheet.Cells["A2"].Value, "A was not 10");

            _worksheet.Cells["A1"].Value = "1F";
            _worksheet.Cells["A2"].Formula = "HEX2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(31d, _worksheet.Cells["A2"].Value, "1F was not 31");

            _worksheet.Cells["A1"].Value = "0000000010";
            _worksheet.Cells["A2"].Formula = "HEX2DEC(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(16d, _worksheet.Cells["A2"].Value, "0000000010 was not 16");

            _worksheet.Cells["A1"].Value = "FFFFFFFFF0";
            _worksheet.Cells["A2"].Formula = "HEX2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(-16d, _worksheet.Cells["A2"].Value, "FFFFFFFFF0 was not -16");

            _worksheet.Cells["A1"].Value = "FFFFFFFF10";
            _worksheet.Cells["A2"].Formula = "HEX2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(-240d, _worksheet.Cells["A2"].Value, "FFFFFFFF10 was not -240");

            _worksheet.Cells["A1"].Value = "111";
            _worksheet.Cells["A2"].Formula = "HEX2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(273d, _worksheet.Cells["A2"].Value, "111 was not 273");
        }

        [TestMethod]
        public void Hex2Oct_Tests()
        {
            _worksheet.Cells["A1"].Value = "A";
            _worksheet.Cells["A2"].Formula = "HEX2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("12", _worksheet.Cells["A2"].Value, "A was not 12");

            _worksheet.Cells["A1"].Value = "000000000F";
            _worksheet.Cells["A2"].Formula = "HEX2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("17", _worksheet.Cells["A2"].Value, "000000000F was not 17");

            _worksheet.Cells["A1"].Value = "8";
            _worksheet.Cells["A2"].Formula = "HEX2OCT(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000010", _worksheet.Cells["A2"].Value, "8 was not 0000000010");

            _worksheet.Cells["A1"].Value = "FFFFFFFFF8";
            _worksheet.Cells["A2"].Formula = "HEX2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("7777777770", _worksheet.Cells["A2"].Value, "FFFFFFFFF0 was not 7777777770");

            _worksheet.Cells["A1"].Value = "1F3";
            _worksheet.Cells["A2"].Formula = "HEX2OCT(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("763", _worksheet.Cells["A2"].Value, "1F3 was not 273");
        }

        [TestMethod]
        public void Oct2Bin_Tests()
        {
            _worksheet.Cells["A1"].Value = "5";
            _worksheet.Cells["A2"].Formula = "OCT2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("101", _worksheet.Cells["A2"].Value, "5 was not 101");

            _worksheet.Cells["A1"].Value = "0000000001";
            _worksheet.Cells["A2"].Formula = "OCT2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1", _worksheet.Cells["A2"].Value, "0000000001 was not 1");

            _worksheet.Cells["A1"].Value = "2";
            _worksheet.Cells["A2"].Formula = "OCT2BIN(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000010", _worksheet.Cells["A2"].Value, "2 was not 0000000010");

            _worksheet.Cells["A1"].Value = "7777777770";
            _worksheet.Cells["A2"].Formula = "OCT2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1111111000", _worksheet.Cells["A2"].Value, "7777777770 was not 1111111000");

            _worksheet.Cells["A1"].Value = "16";
            _worksheet.Cells["A2"].Formula = "OCT2BIN(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1110", _worksheet.Cells["A2"].Value, "1F3 was not 1110");
        }

        [TestMethod]
        public void Oct2Dec_Tests()
        {
            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "OCT2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(8d, _worksheet.Cells["A2"].Value, "10 was not 8");

            _worksheet.Cells["A1"].Value = "22";
            _worksheet.Cells["A2"].Formula = "OCT2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(18d, _worksheet.Cells["A2"].Value, "22 was not 18");

            _worksheet.Cells["A1"].Value = "0000000010";
            _worksheet.Cells["A2"].Formula = "OCT2DEC(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(8d, _worksheet.Cells["A2"].Value, "0000000010 was not 8");

            _worksheet.Cells["A1"].Value = "7777777770";
            _worksheet.Cells["A2"].Formula = "OCT2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(-8d, _worksheet.Cells["A2"].Value, "7777777770 was not -8");

            _worksheet.Cells["A1"].Value = "355";
            _worksheet.Cells["A2"].Formula = "OCT2DEC(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(237d, _worksheet.Cells["A2"].Value, "355 was not 237");
        }

        [TestMethod]
        public void Oct2Hex_Tests()
        {
            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "OCT2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("8", _worksheet.Cells["A2"].Value, "10 was not 8");

            _worksheet.Cells["A1"].Value = "0000000007";
            _worksheet.Cells["A2"].Formula = "OCT2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("7", _worksheet.Cells["A2"].Value, "22 was not 7");

            _worksheet.Cells["A1"].Value = "10";
            _worksheet.Cells["A2"].Formula = "OCT2HEX(A1, 10)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("0000000008", _worksheet.Cells["A2"].Value, "0000000010 was not 0000000008");

            _worksheet.Cells["A1"].Value = "7777777770";
            _worksheet.Cells["A2"].Formula = "OCT2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("FFFFFFFFF8", _worksheet.Cells["A2"].Value, "7777777770 was not FFFFFFFFF8");

            _worksheet.Cells["A1"].Value = "763";
            _worksheet.Cells["A2"].Formula = "OCT2HEX(A1)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual("1F3", _worksheet.Cells["A2"].Value, "763 was not 1F3");
        }

        [TestMethod]
        public void ConvertDistanceTests()
        {
            _worksheet.Cells["A1"].Value = "1";
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"mi\",\"m\")";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(1609.344d, _worksheet.Cells["A2"].Value, "1 mile was not 1608 m");

            _worksheet.Cells["A1"].Value = "4";
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"yd\",\"ft\")";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(12d, _worksheet.Cells["A2"].Value, "4 yards was not 12 ft");

            _worksheet.Cells["A1"].Value = "200";
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"cm\",\"m\")";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(2d, _worksheet.Cells["A2"].Value, "200 cm was not 2 m");
        }

        [TestMethod]
        public void ConvertTimeTests()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"yr\",\"day\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(365.25d, result, "1 yr was not 365.25 d");

            _worksheet.Cells["A1"].Value = 3600;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"sec\",\"hr\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(1d, result, "3600 sec was not 1 hour");
        }

        [TestMethod]
        public void ConvertWeightTests()
        {
            _worksheet.Cells["A1"].Value = 36;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"kg\",\"g\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(36000d, result, "36 kg was not 36000 g");

            _worksheet.Cells["A1"].Value = 2;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"sg\",\"lbm\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(64.3481d, result, "2 sg was not 64.3481 lbm");
        }

        [TestMethod]
        public void ConvertSpeedTests()
        {
            _worksheet.Cells["A1"].Value = 36;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"km/h\",\"m/s\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(10d, result, "36 km/h was not 10 m/s");

            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"admkn\",\"kn\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(1.00064d, result, "36 km/h was not 10 m/s");
        }

        [TestMethod]
        public void ConvertAreaTests()
        {
            _worksheet.Cells["A1"].Value = 36;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"ha\",\"us_acre\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(88.95758d, result, "16 ha was not 88.95758 us_acre");

            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"km2\",\"m2\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(1000000d, result, "1 km2 was not 1000000 m2");
        }

        [TestMethod]
        public void ConvertLiquidTests()
        {
            _worksheet.Cells["A1"].Value = 36;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"pt\",\"lt\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(17.03435d, result, "36 pt was not 17.03436 lt");

            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"gal\",\"tsp\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 4);
            Assert.AreEqual(768d, result, "1 gallon was not 768 tsp");

            _worksheet.Cells["A1"].Value = 1612328564;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"gal\",\"km3\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 4);
            Assert.AreEqual(0.0061, result, "1612328564 gallon was not 0.0061 km3");
        }

        [TestMethod]
        public void ConvertPowerTests()
        {
            _worksheet.Cells["A1"].Value = 190;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"HP\",\"kw\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(141.682976d, result, "190 horsepowers was not 141.682976 kw");
        }

        [TestMethod]
        public void ConvertMagnetismTests()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"T\",\"ga\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(10000d, result, "1 tesla was not 10000 gauss");

            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"ga\",\"T\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(0.0001d, result, "1 gauss was not 0.0001 gauss");
        }

        [TestMethod]
        public void ConvertPressureTests()
        {
            _worksheet.Cells["A1"].Value = 3;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"mmHg\",\"Torr\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(2.99999, result, "3 mmHg was not 2.99999 Torr");

            _worksheet.Cells["A1"].Value = 3000;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"p\",\"psi\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(0.435113d, result, "3000 p was not 0.43511 psi");
        }

        [TestMethod]
        public void ConvertTemperatureTests()
        {
            _worksheet.Cells["A1"].Value = 25;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"C\",\"F\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 5);
            Assert.AreEqual(77d, result, "25 C was not 77 F");

            _worksheet.Cells["A1"].Value = 25;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"C\",\"kel\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(298.15, result, "25 C was not 298.15 kel");

            _worksheet.Cells["A1"].Value = 0;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"fah\",\"C\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(-17.777778, result, "0 F was not -17.777778 C");
        }

        [TestMethod]
        public void ConvertEnergyTests()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"J\",\"e\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(10000000d, result, "1 J was not 10000000 e");

            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"Me\",\"mWh\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(0.027778d, result, "1 Me was not 0.027778 mWh");
        }

        [TestMethod]
        public void ConvertInformationUnitsTests()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"bit\",\"byte\")";
            _worksheet.Cells["A2"].Calculate();
            var result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(0.125d, result, "1 bit was not 0.125 bytes");

            _worksheet.Cells["A1"].Value = 2;
            _worksheet.Cells["A2"].Formula = "CONVERT(A1,\"Gibit\",\"Mibyte\")";
            _worksheet.Cells["A2"].Calculate();
            result = System.Math.Round((double)_worksheet.Cells["A2"].Value, 6);
            Assert.AreEqual(256d, result, "2Gbit was not 256 Mbyte");
        }

        [DataTestMethod]
        [DataRow(1d, "lbm", "g", 453.59237d)]
        [DataRow(1d, "g", "grain", 15.4323583529414d)]
        [DataRow(1d, "ozm", "g", 28.349523125d)]
        [DataRow(1d, "stone", "kg", 6.35029318d)]
        [DataRow(5d, "kg", "lbm", 11.0231131092439d)]
        [DataRow(1d, "mph", "m/s", 0.44704d)]
        [DataRow(100d, "km/h", "mph", 62.1371192237334d)]
        [DataRow(1d, "l", "ml", 1000d)]
        [DataRow(1d, "lt", "dalt", 0.1d)]
        [DataRow(1d, "ml", "tsp", 0.202884136211058d)]
        [DataRow(1d, "m3", "kl", 1d)]
        [DataRow(1d, "dm3", "l", 1d)]
        [DataRow(1d, "cm^3", "ml", 1d)]
        [DataRow(1d, "har", "ar", 100d)]
        [DataRow(1d, "har", "ha", 1d)]
        [DataRow(1d, "km2", "har", 100d)]
        [DataRow(300d, "K", "cel", 26.85d)]
        [DataRow(300d, "kel", "C", 26.85d)]
        [DataRow(300d, "kel", "cel", 26.85d)]
        [DataRow(25d, "C", "cel", 25d)]
        [DataRow(25d, "F", "F", 25d)]
        [DataRow(25d, "kel", "K", 25d)]
        [DataRow(1d, "survey_mi", "m", 1609.34721869444d)]
        [DataRow(1d, "d", "min", 1440d)]
        [DataRow(1d, "s", "msec", 1000d)]
        [DataRow(1d, "uk_gal", "L", 4.54609d)]
        [DataRow(1d, "tspm", "ml", 5d)]
        [DataRow(1d, "hh", "wh", 745.69987158227d)]
        [DataRow(1d, "kPa", "Pa", 1000d)]
        [DataRow(1d, "kcal", "kJ", 4.1868d)]
        [DataRow(1d, "MeV", "J", 1.602176487E-13d)]
        [DataRow(1d, "km^2", "ha", 100d)]
        [DataRow(1d, "kbyte", "bit", 8000d)]
        [DataRow(1d, "kibyte", "bit", 8192d)]
        [DataRow(1d, "pc", "m", 3.08567758128155E+16d)]
        [DataRow(1d, "ly", "m", 9460730472580800.0d)]
        [DataRow(72d, "Pica", "in", 1d)]
        [DataRow(25d, "C", "Rank", 536.67d)]
        [DataRow(25d, "Rank", "K", 13.8888888888889d)]
        [DataRow(25d, "Reau", "F", 88.25d)]
        [DataRow(1d, "mK", "K", 0.001d)]
        public void ConvertShouldReturnSameResultAsExcel(double number, string fromUnit, string toUnit, double expected)
        {
            _worksheet.Cells["A1"].Value = number;
            _worksheet.Cells["A2"].Formula = $"CONVERT(A1,\"{fromUnit}\",\"{toUnit}\")";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(expected, (double)_worksheet.Cells["A2"].Value, System.Math.Abs(expected) * 1E-9);
        }

        [DataTestMethod]
        [DataRow("m", "sec")]
        [DataRow("g", "l")]
        [DataRow("C", "m")]
        [DataRow("m", "C")]
        [DataRow("xyz", "m")]
        [DataRow("", "m")]
        [DataRow("kft", "m")]
        [DataRow("kC", "K")]
        public void ConvertShouldReturnNaWhenUnitsAreNotCompatible(string fromUnit, string toUnit)
        {
            _worksheet.Cells["A2"].Formula = $"CONVERT(1,\"{fromUnit}\",\"{toUnit}\")";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.NA), _worksheet.Cells["A2"].Value);
        }

        [DataTestMethod]
        [DataRow("CONVERT(TRUE,\"m\",\"ft\")", eErrorType.Value)]
        [DataRow("CONVERT(B1,\"m\",\"ft\")", eErrorType.Value)]
        [DataRow("CONVERT(1,\"m\",TRUE)", eErrorType.Value)]
        [DataRow("CONVERT(1,B2,\"m\")", eErrorType.NA)]
        [DataRow("CONVERT(1E+300,\"Ym\",\"ym\")", eErrorType.Num)]
        public void ConvertShouldReturnErrorForInvalidArguments(string formula, eErrorType expected)
        {
            _worksheet.Cells["B1"].Value = true;
            _worksheet.Cells["A2"].Formula = formula;
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(ExcelErrorValue.Create(expected), _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void ConvertShouldReturnOneResultForEachValueInAnArray()
        {
            _worksheet.Cells["A2"].Formula = "CONVERT({1,2},\"m\",\"cm\")";
            _worksheet.Cells["A3"].Formula = "CONVERT(1,{\"m\",\"km\",\"xx\"},\"cm\")";
            _worksheet.Calculate();
            Assert.AreEqual(100d, (double)_worksheet.Cells["A2"].Value, 1E-9);
            Assert.AreEqual(200d, (double)_worksheet.Cells["B2"].Value, 1E-9);
            Assert.AreEqual(100d, (double)_worksheet.Cells["A3"].Value, 1E-9);
            Assert.AreEqual(100000d, (double)_worksheet.Cells["B3"].Value, 1E-6);
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.NA), _worksheet.Cells["C3"].Value);
        }

        [TestMethod]
        public void BitAndTests()
        {
            _worksheet.Cells["A2"].Formula = "BITAND(5,7)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(5, _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void BitOrTests()
        {
            _worksheet.Cells["A2"].Formula = "BITOR(9,12)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(13, _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void BitXorTests()
        {
            _worksheet.Cells["A2"].Formula = "BITXOR(5,6)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(3, _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void BitLshiftTests()
        {
            _worksheet.Cells["A2"].Formula = "BITLSHIFT(3,5)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(96, _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void BitRshiftTests()
        {
            _worksheet.Cells["A2"].Formula = "BITRSHIFT(20,2)";
            _worksheet.Cells["A2"].Calculate();
            Assert.AreEqual(5, _worksheet.Cells["A2"].Value);
        }
    }
}
