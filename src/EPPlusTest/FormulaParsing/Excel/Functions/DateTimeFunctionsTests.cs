/*******************************************************************************
 * You may amend and distribute as you like, but don't remove this header!
 *
 * Required Notice: Copyright (C) EPPlus Software AB. 
 * https://epplussoftware.com
 *
 * This library is free software; you can redistribute it and/or
 * modify it under the terms of the GNU Lesser General Public
 * License as published by the Free Software Foundation; either
 * version 2.1 of the License, or (at your option) any later version.

 * This library is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  
 * See the GNU Lesser General Public License for more details.
 *
 * The GNU Lesser General Public License can be viewed at http://www.opensource.org/licenses/lgpl-license.php
 * If you unfamiliar with this license or have questions about it, here is an http://www.gnu.org/licenses/gpl-faq.html
 *
 * All code and executables are provided "" as is "" with no warranty either express or implied. 
 * The author accepts no liability for any damage or loss of business that this product may cause.
 *
 * Code change notes:
 * 
  Date               Author                       Change
 *******************************************************************************
  01/27/2020         EPPlus Software AB       Initial release EPPlus 5
 *******************************************************************************/
using EPPlusTest.FormulaParsing.TestHelpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateAndTime;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Finance;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.Ranges;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

namespace EPPlusTest.Excel.Functions
{
    [TestClass]
    public class DateTimeFunctionsTests
    {
        private ParsingContext _parsingContext = ParsingContext.Create();

        private double GetTime(int hour, int minute, int second)
        {
            var secInADay = DateTime.Today.AddDays(1).Subtract(DateTime.Today).TotalSeconds;
            var secondsOfExample = (double)(hour * 60 * 60 + minute * 60 + second);
            return secondsOfExample / secInADay;
        }
        [TestMethod]
        public void DateFunctionShouldReturnADate()
        {
            var func = new Date();
            var args = FunctionsHelper.CreateArgs(2012, 4, 3);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(DataType.Date, result.DataType);
        }

        [TestMethod]
        public void DateFunctionShouldReturnACorrectDate()
        {
            var expectedDate = new DateTime(2012, 4, 3);
            var func = new Date();
            var args = FunctionsHelper.CreateArgs(2012, 4, 3);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedDate.ToOADate(), result.Result);
        }

        [TestMethod]
        public void DateFunctionShouldMonthFromPrevYearIfMonthIsNegative()
        {
            var expectedDate = new DateTime(2011, 11, 3);
            var func = new Date();
            var args = FunctionsHelper.CreateArgs(2012, -1, 3);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedDate.ToOADate(), result.Result);
        }

        [TestMethod]
        public void NowFunctionShouldReturnNow()
        {
            var startTime = DateTime.Now;
            Thread.Sleep(1);
            var func = new Now();
            var args = new FunctionArgument[0];
            var result = func.Execute(args, _parsingContext);
            Thread.Sleep(1);
            var endTime = DateTime.Now;
            var resultDate = DateTime.FromOADate((double)result.Result);
            Assert.IsTrue(resultDate > startTime && resultDate < endTime);
        }

        [TestMethod]
        public void TodayFunctionShouldReturnTodaysDate()
        {
            var func = new Today();
            var args = new FunctionArgument[0];
            var result = func.Execute(args, _parsingContext);
            var resultDate = DateTime.FromOADate((double)result.Result);
            Assert.AreEqual(DateTime.Now.Date, resultDate);
        }

        [TestMethod]
        public void DayShouldReturnDayInMonth()
        {
            var date = new DateTime(2012, 3, 12);
            var func = new Day();
            var args = FunctionsHelper.CreateArgs(date.ToOADate());
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(12, result.Result);
        }

        [TestMethod]
        public void DayShouldReturnMonthOfYearWithStringParam()
        {
            var date = new DateTime(2012, 3, 12);
            var func = new Day();
            var result = func.Execute(FunctionsHelper.CreateArgs("2012-03-12"), _parsingContext);
            Assert.AreEqual(12, result.Result);
        }

        [TestMethod]
        public void DaysShouldReturnCorrectResultWithDateTimeTypes()
        {
            var d1 = new DateTime(2015, 1, 1);
            var d2 = new DateTime(2015, 2, 2);
            var func = new Days();
            var result = func.Execute(FunctionsHelper.CreateArgs(d2, d1), _parsingContext);
            Assert.AreEqual(32d, result.Result);
        }

        [TestMethod]
        public void DaysShouldReturnCorrectResultWithDatesAsStrings()
        {
            var d1 = new DateTime(2015, 1, 1).ToString("yyyy-MM-dd");
            var d2 = new DateTime(2015, 2, 2).ToString("yyyy-MM-dd");
            var func = new Days();
            var result = func.Execute(FunctionsHelper.CreateArgs(d2, d1), _parsingContext);
            Assert.AreEqual(32d, result.Result);
        }

        [TestMethod]
        public void MonthShouldReturnMonthOfYear()
        {
            var date = new DateTime(2012, 3, 12);
            var func = new Month();
            var result = func.Execute(FunctionsHelper.CreateArgs(date.ToOADate()), _parsingContext);
            Assert.AreEqual(3, result.Result);
        }

        [TestMethod]
        public void MonthShouldReturnMonthOfYearWithStringParam()
        {
            var date = new DateTime(2012, 3, 12);
            var func = new Month();
            var result = func.Execute(FunctionsHelper.CreateArgs("2012-03-12"), _parsingContext);
            Assert.AreEqual(3, result.Result);
        }

        [TestMethod]
        public void YearShouldReturnCorrectYear()
        {
            var date = new DateTime(2012, 3, 12);
            var func = new Year();
            var result = func.Execute(FunctionsHelper.CreateArgs(date.ToOADate()), _parsingContext);
            Assert.AreEqual(2012, result.Result);
        }

        [TestMethod]
        public void YearShouldReturnCorrectYearWithStringParam()
        {
            var date = new DateTime(2012, 3, 12);
            var func = new Year();
            var result = func.Execute(FunctionsHelper.CreateArgs("2012-03-12"), _parsingContext);
            Assert.AreEqual(2012, result.Result);
        }

        [TestMethod]
        public void TimeShouldReturnACorrectSerialNumber()
        {
            var expectedResult = GetTime(10, 11, 12);
            var func = new Time();
            var result = func.Execute(FunctionsHelper.CreateArgs(10, 11, 12), _parsingContext);
            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        public void TimeValueShouldParseStringCorrectly()
        {
            var expectedResult = GetTime(10, 11, 12);
            var func = new TimeValue();
            var result = func.Execute(FunctionsHelper.CreateArgs("10:11:12"), _parsingContext);
            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        public void TimeShouldHandleSecondOverflow()
        {
            var func = new Time();
            var result = func.Execute(FunctionsHelper.CreateArgs(10, 11, 60), _parsingContext);
            Assert.AreEqual(0.425, Math.Round((double)result.Result, 5));
        }

        [TestMethod]
        public void TimeShouldHandleMinuteOverflow()
        {
            var func = new Time();
            var result = func.Execute(FunctionsHelper.CreateArgs(10, 60, 12), _parsingContext);
            Assert.AreEqual(0.45847, Math.Round((double)result.Result, 5));
        }

        [TestMethod]
        public void TimeShouldHandleHourOverflow()
        {
            var func = new Time();
            var result = func.Execute(FunctionsHelper.CreateArgs(24, 12, 12), _parsingContext);
            Assert.AreEqual(0.00847, Math.Round((double)result.Result, 5));
        }

        [TestMethod]
        public void HourShouldReturnCorrectResult()
        {
            var func = new Hour();
            var result = func.Execute(FunctionsHelper.CreateArgs(GetTime(9, 13, 14)), _parsingContext);
            Assert.AreEqual(9, result.Result);

            result = func.Execute(FunctionsHelper.CreateArgs(GetTime(23, 13, 14)), _parsingContext);
            Assert.AreEqual(23, result.Result);
        }

        [TestMethod]
        public void MinuteShouldReturnCorrectResult()
        {
            var func = new Minute();
            var result = func.Execute(FunctionsHelper.CreateArgs(GetTime(9, 14, 14)), _parsingContext);
            Assert.AreEqual(14, result.Result);

            result = func.Execute(FunctionsHelper.CreateArgs(GetTime(9, 55, 14)), _parsingContext);
            Assert.AreEqual(55, result.Result);
        }

        [TestMethod]
        public void SecondShouldReturnCorrectResult()
        {
            var func = new Second();
            var result = func.Execute(FunctionsHelper.CreateArgs(GetTime(9, 14, 17)), _parsingContext);
            Assert.AreEqual(17, result.Result);
        }

        [TestMethod]
        public void SecondShouldReturnCorrectResultWithStringArgument()
        {
            var func = new Second();
            var result = func.Execute(FunctionsHelper.CreateArgs("2012-03-27 10:11:12"), _parsingContext);
            Assert.AreEqual(12, result.Result);
        }

        [TestMethod]
        public void MinuteShouldReturnCorrectResultWithStringArgument()
        {
            var func = new Minute();
            var result = func.Execute(FunctionsHelper.CreateArgs("2012-03-27 10:11:12"), _parsingContext);
            Assert.AreEqual(11, result.Result);
        }

        [TestMethod]
        public void HourShouldReturnCorrectResultWithStringArgument()
        {
            var func = new Hour();
            var result = func.Execute(FunctionsHelper.CreateArgs("2012-03-27 10:11:12"), _parsingContext);
            Assert.AreEqual(10, result.Result);
        }

        [TestMethod]
        public void WeekdayShouldReturnCorrectResultForASundayWhenReturnTypeIs1()
        {
            var func = new Weekday();
            var result = func.Execute(FunctionsHelper.CreateArgs(new DateTime(2012, 4, 1).ToOADate(), 1), _parsingContext);
            Assert.AreEqual(1, result.Result);
        }

        [TestMethod]
        public void WeekdayShouldReturnCorrectResultForASundayWhenReturnTypeIs2()
        {
            var func = new Weekday();
            var result = func.Execute(FunctionsHelper.CreateArgs(new DateTime(2012, 4, 1).ToOADate(), 2), _parsingContext);
            Assert.AreEqual(7, result.Result);
        }

        [TestMethod]
        public void WeekdayShouldReturnCorrectResultForASundayWhenReturnTypeIs3()
        {
            var func = new Weekday();
            var result = func.Execute(FunctionsHelper.CreateArgs(new DateTime(2012, 4, 1).ToOADate(), 3), _parsingContext);
            Assert.AreEqual(6, result.Result);
        }

        static readonly Dictionary<string, double> MondayToSundayOADict = new Dictionary<string, double>()
        {
            {"Monday",  new DateTime(2026, 3, 9).ToOADate()},
            {"Tuesday",  new DateTime(2026, 3, 10).ToOADate()},
            {"Wednesday",  new DateTime(2026, 3, 11).ToOADate()},
            {"Thursday",  new DateTime(2026, 3, 12).ToOADate()},
            {"Friday",  new DateTime(2026, 3, 13).ToOADate()},
            {"Saturday",  new DateTime(2026, 3, 14).ToOADate()},
            {"Sunday",  new DateTime(2026, 3, 15).ToOADate()}

        };

        [TestMethod]
        [DataRow("Monday", 1)]
        [DataRow("Tuesday", 2)]
        [DataRow("Wednesday", 3)]
        [DataRow("Thursday", 4)]
        [DataRow("Friday", 5)]
        [DataRow("Saturday", 6)]
        [DataRow("Sunday", 7)]
        public void WeekdayWhenTypeIs11ForAllDays(string day, int expectedResult)
        {
            var func = new Weekday();

            var oaDate = MondayToSundayOADict[day];
            var result = func.Execute(FunctionsHelper.CreateArgs(oaDate, 11), _parsingContext);

            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        [DataRow("Monday", 7)]
        [DataRow("Tuesday", 1)]
        [DataRow("Wednesday", 2)]
        [DataRow("Thursday", 3)]
        [DataRow("Friday", 4)]
        [DataRow("Saturday", 5)]
        [DataRow("Sunday", 6)]
        public void WeekdayWhenTypeIs12ForAllDays(string day, int expectedResult)
        {
            var func = new Weekday();

            var oaDate = MondayToSundayOADict[day];
            var result = func.Execute(FunctionsHelper.CreateArgs(oaDate, 12), _parsingContext);

            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        [DataRow("Monday", 6)]
        [DataRow("Tuesday", 7)]
        [DataRow("Wednesday", 1)]
        [DataRow("Thursday", 2)]
        [DataRow("Friday", 3)]
        [DataRow("Saturday", 4)]
        [DataRow("Sunday", 5)]
        public void WeekdayWhenTypeIs13ForAllDays(string day, int expectedResult)
        {
            var func = new Weekday();

            var oaDate = MondayToSundayOADict[day];
            var result = func.Execute(FunctionsHelper.CreateArgs(oaDate, 13), _parsingContext);

            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        [DataRow("Monday", 5)]
        [DataRow("Tuesday", 6)]
        [DataRow("Wednesday", 7)]
        [DataRow("Thursday", 1)]
        [DataRow("Friday", 2)]
        [DataRow("Saturday", 3)]
        [DataRow("Sunday", 4)]
        public void WeekdayWhenTypeIs14ForAllDays(string day, int expectedResult)
        {
            var func = new Weekday();

            var oaDate = MondayToSundayOADict[day];
            var result = func.Execute(FunctionsHelper.CreateArgs(oaDate, 14), _parsingContext);

            Assert.AreEqual(expectedResult, result.Result);
        }


        [TestMethod]
        [DataRow("Monday", 4)]
        [DataRow("Tuesday", 5)]
        [DataRow("Wednesday", 6)]
        [DataRow("Thursday", 7)]
        [DataRow("Friday", 1)]
        [DataRow("Saturday", 2)]
        [DataRow("Sunday", 3)]
        public void WeekdayWhenTypeIs15ForAllDays(string day, int expectedResult)
        {
            var func = new Weekday();

            var oaDate = MondayToSundayOADict[day];
            var result = func.Execute(FunctionsHelper.CreateArgs(oaDate, 15), _parsingContext);

            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        [DataRow("Monday", 3)]
        [DataRow("Tuesday", 4)]
        [DataRow("Wednesday", 5)]
        [DataRow("Thursday", 6)]
        [DataRow("Friday", 7)]
        [DataRow("Saturday", 1)]
        [DataRow("Sunday", 2)]
        public void WeekdayWhenTypeIs16ForAllDays(string day, int expectedResult)
        {
            var func = new Weekday();

            var oaDate = MondayToSundayOADict[day];
            var result = func.Execute(FunctionsHelper.CreateArgs(oaDate, 16), _parsingContext);

            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        [DataRow("Monday", 2)]
        [DataRow("Tuesday", 3)]
        [DataRow("Wednesday", 4)]
        [DataRow("Thursday", 5)]
        [DataRow("Friday", 6)]
        [DataRow("Saturday", 7)]
        [DataRow("Sunday", 1)]
        public void WeekdayWhenTypeIs17ForAllDays(string day, int expectedResult)
        {
            var func = new Weekday();

            var oaDate = MondayToSundayOADict[day];
            var result = func.Execute(FunctionsHelper.CreateArgs(oaDate, 17), _parsingContext);

            Assert.AreEqual(expectedResult, result.Result);
        }

        [TestMethod]
        public void WeekNumShouldReturnCorrectResult()
        {
            var func = new Weeknum();
            var dt1 = new DateTime(2012, 12, 31).ToOADate();
            var dt2 = new DateTime(2012, 1, 1).ToOADate();
            var dt3 = new DateTime(2013, 1, 20).ToOADate();

            var r1 = func.Execute(FunctionsHelper.CreateArgs(dt1), _parsingContext);
            var r2 = func.Execute(FunctionsHelper.CreateArgs(dt2), _parsingContext);
            var r3 = func.Execute(FunctionsHelper.CreateArgs(dt3, 2), _parsingContext);

            Assert.AreEqual(53, r1.Result, "r1.Result was not 53, but " + r1.Result.ToString());
            Assert.AreEqual(1, r2.Result, "r2.Result was not 1, but " + r2.Result.ToString());
            Assert.AreEqual(3, r3.Result, "r3.Result was not 3, but " + r3.Result.ToString());
        }

        [TestMethod]
        public void DateShouldTruncateDecimalArguments()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "DATE(2024,1.5,1)";
                sheet.Cells["A2"].Formula = "DATE(2024,1,1.9)";
                sheet.Cells["A3"].Formula = "EDATE(DATE(2024,1,15),1.9)";
                sheet.Calculate();
                Assert.AreEqual(45292d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(45292d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(45337d, System.Convert.ToDouble(sheet.Cells["A3"].Value), 0);
            }
        }

        [TestMethod]
        public void EdateShouldReturnCorrectResult()
        {
            var func = new Edate();

            var dt1arg = new DateTime(2012, 1, 31).ToOADate();
            var dt2arg = new DateTime(2013, 1, 1).ToOADate();
            var dt3arg = new DateTime(2013, 2, 28).ToOADate();

            var r1 = func.Execute(FunctionsHelper.CreateArgs(dt1arg, 1), _parsingContext);
            var r2 = func.Execute(FunctionsHelper.CreateArgs(dt2arg, -1), _parsingContext);
            var r3 = func.Execute(FunctionsHelper.CreateArgs(dt3arg, 2), _parsingContext);

            var dt1 = DateTime.FromOADate((double) r1.Result);
            var dt2 = DateTime.FromOADate((double)r2.Result);
            var dt3 = DateTime.FromOADate((double)r3.Result);

            var exp1 = new DateTime(2012, 2, 29);
            var exp2 = new DateTime(2012, 12, 1);
            var exp3 = new DateTime(2013, 4, 28);

            Assert.AreEqual(exp1, dt1, "dt1 was not " + exp1.ToString("yyyy-MM-dd") + ", but " + dt1.ToString("yyyy-MM-dd"));
            Assert.AreEqual(exp2, dt2, "dt1 was not " + exp2.ToString("yyyy-MM-dd") + ", but " + dt2.ToString("yyyy-MM-dd"));
            Assert.AreEqual(exp3, dt3, "dt1 was not " + exp3.ToString("yyyy-MM-dd") + ", but " + dt3.ToString("yyyy-MM-dd"));
        }

        [TestMethod]
        public void Days360ShouldReturnCorrectResultWithNoMethodSpecified2()
        {
            var func = new Days360();

            var dt1arg = new DateTime(2013, 1, 1).ToOADate();
            var dt2arg = new DateTime(2013, 3, 31).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg), _parsingContext);

            Assert.AreEqual(90, result.Result);
        }

        [TestMethod]
        public void Days360ShouldReturnCorrectResultWithEuroMethodSpecified()
        {
            var func = new Days360();

            var dt1arg = new DateTime(2013, 1, 1).ToOADate();
            var dt2arg = new DateTime(2013, 3, 31).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg, true), _parsingContext);

            Assert.AreEqual(89, result.Result);
        }

        [TestMethod]
        public void Days360ShouldHandleFebWithEuroMethodSpecified()
        {
            var func = new Days360();

            var dt1arg = new DateTime(2012, 2, 29).ToOADate();
            var dt2arg = new DateTime(2013, 2, 28).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg, true), _parsingContext);

            Assert.AreEqual(359, result.Result);
        }

        [TestMethod]
        public void Days360ShouldHandleFebWithUsMethodSpecified()
        {
            var func = new Days360();

            var dt1arg = new DateTime(2012, 2, 29).ToOADate();
            var dt2arg = new DateTime(2013, 2, 28).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg, false), _parsingContext);

            Assert.AreEqual(358, result.Result);
        }

        [TestMethod]
        public void Days360ShouldHandleFebWithUsMethodSpecified2()
        {
            var func = new Days360();

            var dt1arg = new DateTime(2013, 2, 28).ToOADate();
            var dt2arg = new DateTime(2013, 3, 31).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg, false), _parsingContext);

            Assert.AreEqual(30, result.Result);
        }

        [TestMethod]
        public void YearFracShouldReturnCorrectResultWithUsBasis()
        {
            var func = new Yearfrac();
            var dt1arg = new DateTime(2013, 2, 28).ToOADate();
            var dt2arg = new DateTime(2013, 3, 31).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg), _parsingContext);

            var roundedResult = Math.Round((double) result.Result, 4);

            Assert.IsTrue(Math.Abs(0.0861 - roundedResult) < double.Epsilon);
        }
        [TestMethod]
        public void YearFracShouldReturnCorrectResultWithEuroBasis()
        {
            var func = new Yearfrac();
            var dt1arg = new DateTime(2013, 2, 28).ToOADate();
            var dt2arg = new DateTime(2013, 3, 31).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg, 4), _parsingContext);

            var roundedResult = Math.Round((double)result.Result, 4);

            Assert.IsTrue(Math.Abs(0.0889 - roundedResult) < double.Epsilon);
        }

        [TestMethod]
        public void YearFracActualActual()
        {
            var func = new Yearfrac();
            var dt1arg = new DateTime(2012, 2, 28).ToOADate();
            var dt2arg = new DateTime(2013, 3, 31).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(dt1arg, dt2arg, 1), _parsingContext);

            var roundedResult = Math.Round((double)result.Result, 4);

            Assert.IsTrue(Math.Abs(1.0862 - roundedResult) < double.Epsilon);
        }

        [TestMethod]
        public void IsoWeekShouldReturn1When1StJan()
        {
            var func = new IsoWeekNum();
            var arg = new DateTime(2013, 1, 1).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(arg), _parsingContext);

            Assert.AreEqual(1, result.Result);
        }

        [TestMethod]
        public void EomonthShouldReturnCorrectResultWithPositiveArg()
        {
            var func = new Eomonth();
            var arg = new DateTime(2013, 2, 2).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(arg, 3), _parsingContext);

            Assert.AreEqual(41425d, result.Result);
        }

        [TestMethod]
        public void EomonthShouldReturnCorrectResultWithNegativeArg()
        {
            var func = new Eomonth();
            var arg = new DateTime(2013, 2, 2).ToOADate();

            var result = func.Execute(FunctionsHelper.CreateArgs(arg, -3), _parsingContext);

            Assert.AreEqual(41243d, result.Result);
        }

        [TestMethod]
        public void WorkdayShouldHandleStartDateOnAWeekend()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "WORKDAY(DATE(2024,3,9),5)";
                sheet.Cells["A2"].Formula = "WORKDAY(DATE(2024,3,8),5)";
                sheet.Cells["A3"].Formula = "WORKDAY(DATE(2006,12,31),-5)";
                sheet.Cells["A4"].Formula = "WORKDAY.INTL(DATE(2024,3,9),5)";
                sheet.Calculate();
                Assert.AreEqual(45366d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(45366d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(39076d, System.Convert.ToDouble(sheet.Cells["A3"].Value), 0);
                Assert.AreEqual(45366d, System.Convert.ToDouble(sheet.Cells["A4"].Value), 0);
            }
        }

        [TestMethod]
        public void WorkdayShouldReturnCorrectResultIfNoHolidayIsSupplied()
        {
            var inputDate = new DateTime(2014, 1, 1).ToOADate();
            var expectedDate = new DateTime(2014, 1, 29).ToOADate();

            var func = new Workday();
            var args = FunctionsHelper.CreateArgs(inputDate, 20);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedDate, result.Result);
        }

        [TestMethod]
        public void WorkdayShouldReturnCorrectResultWithNegativeArg()
        {
            var inputDate = new DateTime(2016, 6, 15).ToOADate();
            var expectedDate = new DateTime(2016, 5, 4).ToOADate();

            var func = new Workday();
            var args = FunctionsHelper.CreateArgs(inputDate, -30);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(DateTime.FromOADate(expectedDate), DateTime.FromOADate((double)result.Result));
        }

        [TestMethod]
        public void WorkdayShouldReturnCorrectResultWithFourDaysSupplied()
        {
            var inputDate = new DateTime(2014, 1, 1).ToOADate();
            var expectedDate = new DateTime(2014, 1, 7).ToOADate();

            var func = new Workday();
            var args = FunctionsHelper.CreateArgs(inputDate, 4);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedDate, result.Result);
        }

        [TestMethod]
        public void WorkdayWithNegativeArgShouldReturnCorrectWhenArrayOfHolidayDatesIsSupplied()
        {
            var inputDate = new DateTime(2016, 7, 27).ToOADate();
            var holidayDate1 = new DateTime(2016, 7, 11).ToOADate();
            var holidayDate2 = new DateTime(2016, 7, 8).ToOADate();
            var expectedDate = new DateTime(2016, 6, 13).ToOADate();

            var func = new Workday();
            var args = FunctionsHelper.CreateArgs(inputDate, -30, InMemoryRange.GetFromArray(holidayDate1, holidayDate2));
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedDate, result.Result);
        }

        [TestMethod]
        public void WorkdayWithNegativeArgShouldReturnCorrectWhenRangeWithHolidayDatesIsSupplied()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Value = new DateTime(2016, 7, 27).ToOADate();
                ws.Cells["B1"].Value = new DateTime(2016, 7, 11).ToOADate();
                ws.Cells["B2"].Value = new DateTime(2016, 7, 8).ToOADate();
                ws.Cells["B3"].Formula = "WORKDAY(A1,-30, B1:B2)";
                ws.Calculate();

                var expectedDate = new DateTime(2016, 6, 13).ToOADate();
                var actualDate = ws.Cells["B3"].Value;
                Assert.AreEqual(expectedDate, actualDate);
            } 
        }

        [TestMethod]
        public void WorkdayIntlShouldCalculateWeekendOnly()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["B1"].Value = new DateTime(2015, 12, 1).ToOADate();
                ws.Cells["B3"].Formula = "WORKDAY.INTL(B1,25)";
                ws.Calculate();

                var expectedDate = new DateTime(2016, 1, 5).ToOADate();
                var actualDate = ws.Cells["B3"].Value;
                Assert.AreEqual(expectedDate, actualDate);
            }
        }

        [TestMethod]
        public void WorkdayIntlShouldCalculateHolidaysStringArg()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["B1"].Value = new DateTime(2015, 12, 1).ToOADate();
                ws.Cells["B2"].Value = new DateTime(2015, 12, 25).ToOADate();
                ws.Cells["B3"].Value = new DateTime(2015, 12, 28).ToOADate();
                ws.Cells["B4"].Value = new DateTime(2016, 1, 1).ToOADate();
                ws.Cells["B7"].Formula = "WORKDAY.INTL(B1,25,\"0000111\")";
                ws.Calculate();

                var expectedDate = new DateTime(2016, 1, 13).ToOADate();
                var actualDate = ws.Cells["B7"].Value;
                Assert.AreEqual(expectedDate, actualDate);
            }
        }

        [TestMethod]
        public void WorkdayIntlShouldCalculateHolidays()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["B1"].Value = new DateTime(2015, 12, 1).ToOADate();
                ws.Cells["B2"].Value = new DateTime(2015, 12, 25).ToOADate();
                ws.Cells["B3"].Value = new DateTime(2015, 12, 28).ToOADate();
                ws.Cells["B4"].Value = new DateTime(2016, 1, 1).ToOADate();
                ws.Cells["B7"].Formula = "WORKDAY.INTL(B1,25,1,B2:B4)";
                ws.Calculate();

                var expectedDate = new DateTime(2016, 1, 8).ToOADate();
                var actualDate = ws.Cells["B7"].Value;
                Assert.AreEqual(expectedDate, actualDate);
            }
        }

        [TestMethod]
        public void NetworkdaysShouldReturnNumberOfDays()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Formula = "NETWORKDAYS(DATE(2016,1,1), DATE(2016,1,20))";
                ws.Calculate();
                Assert.AreEqual(14, ws.Cells["A1"].Value);
            }
        }

        [TestMethod]
        public void NetworkdaysShouldReturnNumberOfDaysWithHolidayRange()
        {
            using (MemoryStream ms = new MemoryStream())
            {
                // do something...
                using (var package = new ExcelPackage())
                {
                    package.Load(ms);
                }
            }
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Formula = "NETWORKDAYS(DATE(2016,1,1), DATE(2016,1,20),B1)";
                ws.Cells["B1"].Formula = "DATE(2016,1,15)";
                ws.Calculate();
                Assert.AreEqual(13, ws.Cells["A1"].Value);
            }
        }

        [TestMethod]
        public void NetworkdaysNegativeShouldReturnNumberOfDays()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Formula = "NETWORKDAYS(DATE(2016,1,1), DATE(2015,12,20))";
                ws.Calculate();
                //Excel returns a negative value when the start date is after the end date.
                Assert.AreEqual(-10, ws.Cells["A1"].Value);
            }
        }

        [TestMethod]
        public void NetworkdayIntlShouldUseWeekendArg()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Formula = "NETWORKDAYS.INTL(DATE(2016,1,1), DATE(2016,1,20), 11)";
                ws.Calculate();
                Assert.AreEqual(17, ws.Cells["A1"].Value);
            }
        }

        [TestMethod]
        public void NetworkdayIntlShouldUseWeekendStringArg()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Formula = "NETWORKDAYS.INTL(DATE(2016,1,1), DATE(2016,1,20), \"0000011\")";
                ws.Calculate();
                Assert.AreEqual(14, ws.Cells["A1"].Value);
            }
        }

        [TestMethod]
        public void NetworkdayIntlShouldReduceHoliday()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Formula = "NETWORKDAYS.INTL(DATE(2016,1,1), DATE(2016,1,20), \"0000011\", DATE(2016,1,4))";
                ws.Calculate();
                Assert.AreEqual(13, ws.Cells["A1"].Value);
            }
        }

        [TestMethod]
        public void NetworkdayIntlWithHourAndMinuteDate()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Value = new DateTime(2025, 09, 30, 7, 30, 0);
                ws.Cells["A2"].Value = new DateTime(2025, 09, 30, 17, 30, 0);
                ws.Cells["A3"].Formula = "NETWORKDAYS.INTL(A1, A2)";
                ws.Calculate();
                Assert.AreEqual(1, ws.Cells["A3"].Value);
            }
        }

        [TestMethod]
        public void NetworkdayIntlWithSecondsDate()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Value = new DateTime(2025, 09, 30, 7, 30, 0);
                ws.Cells["A2"].Value = new DateTime(2025, 10, 30, 17, 30, 0, 48);
                ws.Cells["A3"].Formula = "NETWORKDAYS.INTL(A1, A2)";
                ws.Calculate();
                Assert.AreEqual(23, ws.Cells["A3"].Value);
            }
        }

        [TestMethod]
        public void TimeAddition()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("test");
                ws.Cells["A1"].Formula = "1 + Time(10,0,0)";
                ws.Calculate();
                var result = Convert.ToDouble(ws.Cells["A1"].Value);
                result = Math.Round(result, 2);
                Assert.AreEqual(1.42d, result);
            }
        }

        [TestMethod]
        public void DateShouldAdd1900ToYearsBelow1900()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "DATE(108,1,2)";
                sheet.Cells["A2"].Formula = "DATE(1899,12,31)";
                sheet.Cells["A3"].Formula = "DATE(-1,1,1)";
                sheet.Cells["A4"].Formula = "DATE(10000,1,1)";
                sheet.Cells["A5"].Formula = "DATE(1900,1,-1)";
                sheet.Calculate();
                Assert.AreEqual(39449d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(693962d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Num), sheet.Cells["A3"].Value);
                Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Num), sheet.Cells["A4"].Value);
                Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Num), sheet.Cells["A5"].Value);
            }
        }

        [TestMethod]
        public void NetworkdaysShouldReturnNegativeValueAndCountDuplicateHolidaysOnce()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["B1"].Value = new DateTime(2024, 1, 2);
                sheet.Cells["B2"].Value = new DateTime(2024, 1, 2);
                sheet.Cells["A1"].Formula = "NETWORKDAYS(DATE(2024,1,31),DATE(2024,1,1))";
                sheet.Cells["A2"].Formula = "NETWORKDAYS.INTL(DATE(2024,1,31),DATE(2024,1,1))";
                sheet.Cells["A3"].Formula = "NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31),B1:B2)";
                sheet.Calculate();
                Assert.AreEqual(-23d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(-23d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(22d, System.Convert.ToDouble(sheet.Cells["A3"].Value), 0);
            }
        }

        [TestMethod]
        public void WeeknumShouldHandleReturnType17And21()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "WEEKNUM(DATE(2012,3,9),21)";
                sheet.Cells["A2"].Formula = "WEEKNUM(DATE(2012,3,9),17)";
                sheet.Cells["A3"].Formula = "WEEKNUM(DATE(2021,1,1),21)";
                sheet.Calculate();
                Assert.AreEqual(10d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(10d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(53d, System.Convert.ToDouble(sheet.Cells["A3"].Value), 0);
            }
        }

        [TestMethod]
        public void YearfracShouldHandleLeapDayStart()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "YEARFRAC(DATE(2024,2,29),DATE(2025,2,28),1)";
                sheet.Calculate();
                Assert.AreEqual(365d / 366, System.Convert.ToDouble(sheet.Cells["A1"].Value), 1E-12);
            }
        }

        [TestMethod]
        public void DateValueShouldIgnoreTime()
        {
            // Issue #2643
            var culture = System.Threading.Thread.CurrentThread.CurrentCulture;
            System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("en-US");
            try
            {
                using (var package = new ExcelPackage())
                {
                    var sheet = package.Workbook.Worksheets.Add("test");
                    sheet.Cells["A1"].Formula = "DATEVALUE(\"2024-03-05 13:45:00\")";
                    sheet.Calculate();
                    Assert.AreEqual(45356d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                }
            }
            finally
            {
                System.Threading.Thread.CurrentThread.CurrentCulture = culture;
            }
        }
    }
}
