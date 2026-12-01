/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for TableLoader after a failed load
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables;
using EPPlus.Fonts.OpenType.Tables.Name;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Threading;

namespace EPPlus.Fonts.OpenType.Tests.Tables
{
    /// <summary>
    /// Tests that a TableLoader whose LoadInternal throws does not leave later callers waiting
    /// forever, and that successful loads are still cached.
    /// </summary>
    [TestClass]
    public class TableLoaderFailureTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        /// <summary>
        /// Loader whose LoadInternal behaviour is set by the test. Uses a made-up table name so it
        /// does not interfere with the font's real tables.
        /// </summary>
        private sealed class TestTableLoader : TableLoader<NameTable>
        {
            private int _calls;

            public TestTableLoader(TableLoaderSettings settings) : base(settings, "TST1") { }

            /// <summary>Called with the 1-based call number; returns the table or throws.</summary>
            public Func<int, NameTable> Behaviour { get; set; } = _ => new NameTable();

            public int Calls => _calls;

            protected override NameTable LoadInternal()
            {
                int call = Interlocked.Increment(ref _calls);
                return Behaviour(call);
            }
        }

        private static TestTableLoader CreateLoader()
        {
            var font = new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf")));
            return new TestTableLoader(font._tblSettings);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Load_AfterFailedLoad_NextCallDoesNotHang()
        {
            var loader = CreateLoader();
            var table = new NameTable();
            loader.Behaviour = call =>
            {
                if (call == 1) throw new InvalidDataException("Simulated malformed table");
                return table;
            };

            Assert.ThrowsExactly<InvalidDataException>(() => loader.Load());

            var result = loader.Load();

            Assert.AreSame(table, result);
            Assert.AreEqual(2, loader.Calls);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Load_FailedLoad_ReleasesWaitingThread()
        {
            var loader = CreateLoader();
            var table = new NameTable();
            using var entered = new ManualResetEvent(false);
            using var release = new ManualResetEvent(false);

            loader.Behaviour = call =>
            {
                if (call == 1)
                {
                    entered.Set();
                    release.WaitOne();
                    throw new InvalidDataException("Simulated malformed table");
                }
                return table;
            };

            Exception? firstError = null;
            var first = new Thread(() =>
            {
                try { loader.Load(); } catch (Exception ex) { firstError = ex; }
            });
            first.Start();
            Assert.IsTrue(entered.WaitOne(2000), "The first load never started.");

            NameTable? secondResult = null;
            var second = new Thread(() => secondResult = loader.Load());
            second.Start();
            Thread.Sleep(200);      // let the second thread reach Monitor.Wait
            release.Set();          // the first load now throws

            Assert.IsTrue(first.Join(2000), "The first load did not finish.");
            Assert.IsInstanceOfType(firstError, typeof(InvalidDataException));
            Assert.IsTrue(second.Join(2000), "The waiting thread was not released after the failed load.");
            Assert.AreSame(table, secondResult);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Load_Success_IsCachedAsBefore()
        {
            var loader = CreateLoader();

            var first = loader.Load();
            var second = loader.Load();

            Assert.IsNotNull(first);
            Assert.AreSame(first, second);
            Assert.AreEqual(1, loader.Calls);
        }
    }
}
