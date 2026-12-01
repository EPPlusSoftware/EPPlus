/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Read amount measurement for GSUB/GPOS parsing
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Tables
{
    /// <summary>
    /// Reports how many bytes the GSUB and GPOS parsers read relative to the table length.
    /// Shared offsets (coverage tables, class definitions) make real fonts read some parts
    /// more than once, so the ratio is above 1. This is the basis for a read budget.
    /// </summary>
    [TestClass]
    public class LayoutTableReadAmountTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        [TestMethod]
        public void GsubGpos_ReadAmount_ReportedForTestFonts()
        {
            var files = Directory.GetFiles(FontFolder)
                .Where(f => f.EndsWith(".ttf", StringComparison.OrdinalIgnoreCase) ||
                            f.EndsWith(".otf", StringComparison.OrdinalIgnoreCase))
                .OrderBy(f => f)
                .ToList();

            Assert.IsTrue(files.Count > 0, "No test fonts found in " + FontFolder);
            Console.WriteLine($"{"Font",-45} {"Table",-5} {"Length",10} {"Read",12} {"Ratio",8}");

            int measured = 0;
            foreach (var file in files)
            {
                var font = new OpenTypeFont(File.ReadAllBytes(file));
                var name = Path.GetFileName(file);

                if (font.TableRecords.ContainsKey(TableNames.Gsub))
                {
                    _ = font.GsubTable;
                    var loader = TableLoaders.GetGsubTableLoader(font._tblSettings);
                    Report(name, "GSUB", loader.TableLength, loader.LastLoadBytesRead);
                    Assert.IsTrue(loader.LastLoadBytesRead > 0, $"{name}: GSUB read no bytes");
                    AssertWithinBudget(name, "GSUB", loader.TableLength, loader.LastLoadBytesRead);
                    measured++;
                }

                if (font.TableRecords.ContainsKey(TableNames.Gpos))
                {
                    _ = font.GposTable;
                    var loader = TableLoaders.GetGposTableLoader(font._tblSettings);
                    Report(name, "GPOS", loader.TableLength, loader.LastLoadBytesRead);
                    Assert.IsTrue(loader.LastLoadBytesRead > 0, $"{name}: GPOS read no bytes");
                    AssertWithinBudget(name, "GPOS", loader.TableLength, loader.LastLoadBytesRead);
                    measured++;
                }
            }

            Assert.IsTrue(measured > 0, "No test font has a GSUB or GPOS table");
        }

        /// <summary>
        /// Real fonts must stay within the layout read budget, otherwise their GSUB/GPOS would be ignored.
        /// </summary>
        private static void AssertWithinBudget(string font, string table, uint length, long read)
        {
            long budget = Math.Max(TableLoader<FontTableBase>.LayoutReadBudgetMinimum,
                                   TableLoader<FontTableBase>.LayoutReadBudgetFactor * (long)length);
            Assert.IsTrue(read <= budget, $"{font}: {table} read {read} bytes, over the budget of {budget}.");
        }

        private static void Report(string font, string table, uint length, long read)
        {
            double ratio = length == 0 ? 0 : (double)read / length;
            Console.WriteLine($"{font,-45} {table,-5} {length,10} {read,12} {ratio,8:F2}");
        }
    }
}
