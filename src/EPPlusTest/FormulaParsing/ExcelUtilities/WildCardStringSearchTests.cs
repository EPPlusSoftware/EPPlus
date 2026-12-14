/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/14/2026         EPPlus Software AB       Wildcard search without regular expressions
 *************************************************************************************************/
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.FormulaParsing.ExcelUtilities;

namespace EPPlusTest.ExcelUtilities
{
    [TestClass]
    public class WildCardStringSearchTests
    {
        [DataTestMethod]
        [DataRow("Profit Margin", "m?r", 0, 7)]
        [DataRow("Profit Margin", "p*t", 0, 0)]
        [DataRow("Profit Margin", "M*n", 1, 7)]
        [DataRow("Profit Margin", "MARGIN", 0, 7)]
        [DataRow("Profit Margin", "*", 3, 3)]
        [DataRow("Profit Margin", "*gin", 0, 0)]
        [DataRow("Profit Margin", "*gin", 8, 8)]
        [DataRow("Profit Margin", "fit*", 0, 3)]
        [DataRow("Profit Margin", "?", 12, 12)]
        [DataRow("Profit Margin", "??", 12, -1)]
        [DataRow("Profit Margin", "t*x", 0, -1)]
        [DataRow("abc", "x?", 0, -1)]
        [DataRow("aab", "a*b", 0, 0)]
        [DataRow("xaab", "a?b", 0, 1)]
        [DataRow("xaxab", "a?b", 0, -1)]
        [DataRow("a**b", "*~**", 0, 0)]
        [DataRow("ab*c", "b~*c", 0, 1)]
        [DataRow("what? yes", "~?", 0, 4)]
        [DataRow("a~b", "~~", 0, 1)]
        [DataRow("a~b", "a~b", 0, 0)]
        [DataRow("ends with ~", "h ~", 0, 8)]
        [DataRow("abc", "c*", 3, -1)]
        [DataRow("", "*", 0, 0)]
        public void IndexOfShouldFindFirstMatch(string text, string pattern, int startIndex, int expected)
        {
            Assert.AreEqual(expected, WildCardStringSearch.IndexOf(text, pattern, startIndex));
        }

        [TestMethod]
        public void IndexOfShouldReturnNoMatchForManyWildCardsWithoutBacktracking()
        {
            // A pattern like this makes a backtracking regular expression try a polynomial number of combinations.
            var text = new string('a', 20000);
            Assert.AreEqual(-1, WildCardStringSearch.IndexOf(text, "*a*a*a*a*a*a*a*b", 0));
            Assert.AreEqual(0, WildCardStringSearch.IndexOf(text + "b", "*a*a*a*a*a*a*a*b", 0));
        }

        [DataTestMethod]
        [DataRow("abc", false)]
        [DataRow("a*c", true)]
        [DataRow("a?c", true)]
        [DataRow("a~c", true)]
        [DataRow(null, false)]
        public void HasWildCards(string pattern, bool expected)
        {
            Assert.AreEqual(expected, WildCardStringSearch.HasWildCards(pattern));
        }
    }
}
