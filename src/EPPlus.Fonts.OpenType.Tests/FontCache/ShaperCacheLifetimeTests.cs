/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/02/2026         EPPlus Software AB           Tests for releasing cached shapers
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using System.Threading;

namespace EPPlus.Fonts.OpenType.Tests.FontCache
{
    /// <summary>
    /// Tests that the shapers an engine caches per thread, and the fonts they hold, are released
    /// when the engine is disposed or abandoned, also on threads that stay alive afterwards, such as
    /// thread-pool threads. They are also still cached per thread while the engine is in use.
    /// </summary>
    [TestClass]
    public class ShaperCacheLifetimeTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        /// <summary>
        /// A thread that stays alive and runs work items on request, like a thread-pool thread.
        /// </summary>
        private sealed class LiveThread : IDisposable
        {
            private readonly BlockingCollection<Action> _work = new BlockingCollection<Action>();
            private readonly Thread _thread;

            internal LiveThread()
            {
                _thread = new Thread(() =>
                {
                    while (RunNext())
                    {
                    }
                });
                _thread.IsBackground = true;
                _thread.Start();
            }

            /// <summary>
            /// Takes one work item and runs it. A separate method that is not inlined, so the item,
            /// and what it captured, is no longer referenced from the thread's stack once it has
            /// run. A local in the thread's own loop can stay reachable in an optimized build while
            /// the thread waits for the next item.
            /// </summary>
            [MethodImpl(MethodImplOptions.NoInlining)]
            private bool RunNext()
            {
                Action? action;
                if (!_work.TryTake(out action, Timeout.Infinite))
                    return false;
                action();
                return true;
            }

            internal T Run<T>(Func<T> func)
            {
                T result = default(T)!;
                Exception? error = null;
                using (var done = new ManualResetEventSlim())
                {
                    _work.Add(() =>
                    {
                        try { result = func(); }
                        catch (Exception ex) { error = ex; }
                        finally { done.Set(); }
                    });
                    done.Wait();
                }
                if (error != null)
                    throw new AssertFailedException("Work on the live thread failed.", error);
                return result;
            }

            public void Dispose()
            {
                _work.CompleteAdding();
                _thread.Join();
                _work.Dispose();
            }
        }

        private static OpenTypeFontEngine CreateEngine()
        {
            return new OpenTypeFontEngine(cfg =>
            {
                foreach (var folder in FontFolders)
                    cfg.FontDirectories.Add(folder);
                cfg.SearchSystemDirectories = false;
            });
        }

        /// <summary>
        /// Shapes text with the engine on the calling thread and returns a weak reference to the
        /// shaper. Not inlined, so no strong reference to the shaper is left in the caller.
        /// </summary>
        [MethodImpl(MethodImplOptions.NoInlining)]
        private static WeakReference ShapeAndGetShaperReference(OpenTypeFontEngine engine)
        {
            var shaper = engine.GetTextShaper("Roboto", FontSubFamily.Regular);
            shaper.Shape("Hello World");
            return new WeakReference(shaper);
        }

        /// <summary>
        /// Creates an engine that is only referenced from this method, shapes text with it on
        /// <paramref name="thread"/> (or the calling thread if null) and abandons it.
        /// </summary>
        [MethodImpl(MethodImplOptions.NoInlining)]
        private static WeakReference ShapeWithAbandonedEngine(LiveThread? thread)
        {
            var engine = CreateEngine();
            return thread != null
                ? thread.Run(() => ShapeAndGetShaperReference(engine))
                : ShapeAndGetShaperReference(engine);
        }

        private static void CollectGarbage()
        {
            // Twice around the finalizers: an abandoned engine's cache is released by a finalizer.
            for (int i = 0; i < 2; i++)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            GC.Collect();
        }

        [TestMethod]
        public void Dispose_ReleasesShapersCreatedOnOtherThreads()
        {
            using (var thread = new LiveThread())
            {
                var engine = CreateEngine();
                var shaper = thread.Run(() => ShapeAndGetShaperReference(engine));

                engine.Dispose();
                CollectGarbage();

                // The engine itself is still referenced: Dispose alone must release the shaper.
                Assert.IsFalse(shaper.IsAlive, "The shaper cached on the other thread was not released by Dispose.");
                GC.KeepAlive(engine);
            }
        }

        [TestMethod]
        public void AbandonedEngine_ReleasesShapersCreatedOnOtherThreads()
        {
            using (var thread = new LiveThread())
            {
                var shaper = ShapeWithAbandonedEngine(thread);

                CollectGarbage();

                Assert.IsFalse(shaper.IsAlive, "The shaper cached on the other thread was kept alive after the engine was abandoned.");
            }
        }

        [TestMethod]
        public void AbandonedEngine_ReleasesShapersCreatedOnSameThread()
        {
            var shaper = ShapeWithAbandonedEngine(null);

            CollectGarbage();

            Assert.IsFalse(shaper.IsAlive, "The shaper cached on this thread was kept alive after the engine was abandoned.");
        }

        [TestMethod]
        public void Shapers_AreCachedPerThread()
        {
            using (var thread = new LiveThread())
            using (var engine = CreateEngine())
            {
                var first = engine.GetTextShaper("Roboto", FontSubFamily.Regular);
                var second = engine.GetTextShaper("Roboto", FontSubFamily.Regular);
                var onOtherThread = thread.Run(() => engine.GetTextShaper("Roboto", FontSubFamily.Regular));
                var onOtherThreadAgain = thread.Run(() => engine.GetTextShaper("Roboto", FontSubFamily.Regular));

                Assert.AreSame(first, second);
                Assert.AreSame(onOtherThread, onOtherThreadAgain);
                Assert.AreNotSame(first, onOtherThread);
            }
        }

        [TestMethod]
        public void ClearFontCache_ClearsCurrentThreadOnly()
        {
            using (var thread = new LiveThread())
            using (var engine = CreateEngine())
            {
                var before = engine.GetTextShaper("Roboto", FontSubFamily.Regular);
                var otherBefore = thread.Run(() => engine.GetTextShaper("Roboto", FontSubFamily.Regular));

                engine.ClearFontCache();

                var after = engine.GetTextShaper("Roboto", FontSubFamily.Regular);
                var otherAfter = thread.Run(() => engine.GetTextShaper("Roboto", FontSubFamily.Regular));

                Assert.AreNotSame(before, after);
                Assert.AreSame(otherBefore, otherAfter);
            }
        }

        [TestMethod]
        public void GetTextShaper_AfterDispose_Throws()
        {
            var engine = CreateEngine();
            engine.GetTextShaper("Roboto", FontSubFamily.Regular);
            engine.Dispose();

            Assert.ThrowsExactly<ObjectDisposedException>(() => engine.GetTextShaper("Roboto", FontSubFamily.Regular));
        }
    }
}
