using EPPlus.Fonts.OpenType.FontResolver;
using EPPlus.Fonts.OpenType.Subsetting;
using OfficeOpenXml.Interfaces.Fonts;

namespace EPPlus.Fonts.OpenType.Tests.FontResolver
{
    /// <summary>
    /// Tests for <see cref="FontResolutionMode"/>: the font text is measured with for web output that
    /// embeds its fonts, and for web output that references them by name.
    ///
    /// The engines search only the test font folder, so Calibri and the other Office fonts are never
    /// installed here.
    /// </summary>
    [TestClass]
    public class WebFontResolutionTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static OpenTypeFontEngine CreateEngine(Action<IEpplusFontConfiguration>? configure = null)
        {
            return new OpenTypeFontEngine(cfg =>
            {
                foreach (var folder in FontFolders)
                    cfg.FontDirectories.Add(folder);
                cfg.SearchSystemDirectories = false;
                configure?.Invoke(cfg);
            });
        }

        private static string FamilyOf(WebFontResolution resolution)
        {
            Assert.IsNotNull(resolution.Font, "No font was resolved.");
            return resolution.Font.GetEnglishFontFamilyName();
        }

        // -----------------------------------------------------------------------------------------
        // Metric-compatible fallbacks
        // -----------------------------------------------------------------------------------------

        [TestMethod]
        [DataRow("Calibri", "Carlito")]
        [DataRow("Carlito", "Calibri")]
        [DataRow("Cambria", "Caladea")]
        [DataRow("Arial", "Liberation Sans")]
        [DataRow("Arial", "Arimo")]
        [DataRow("Helvetica", "Nimbus Sans")]
        [DataRow("Times New Roman", "Tinos")]
        [DataRow("Courier New", "Liberation Mono")]
        [DataRow("Georgia", "Gelasio")]
        [DataRow("Segoe UI", "Selawik")]
        [DataRow("calibri", "CARLITO")]
        public void MetricCompatible_KnownClones(string font, string fallback)
        {
            Assert.IsTrue(MetricCompatibleFonts.IsMetricCompatible(font, fallback));
        }

        [TestMethod]
        [DataRow("Calibri", "Liberation Sans")]
        [DataRow("Calibri", "Arial")]
        [DataRow("Aptos Narrow", "Calibri")]
        [DataRow("Aptos Narrow", "Arial Narrow")]
        [DataRow("Verdana", "DejaVu Sans")]
        [DataRow("Segoe UI", "Liberation Sans")]
        [DataRow("Calibri", "Calibri")]
        public void MetricCompatible_LookAlikesAreNot(string font, string fallback)
        {
            Assert.IsFalse(MetricCompatibleFonts.IsMetricCompatible(font, fallback));
        }

        [TestMethod]
        public void EveryMetricCompatibleEntry_IsInTheBuiltinChain()
        {
            // A pair is only used through the chain, so a pair without its chain entry is a mistake.
            foreach (var pair in new[] { ("Calibri", "Carlito"), ("Cambria", "Caladea"), ("Arial", "Liberation Sans"),
                                         ("Times New Roman", "Liberation Serif"), ("Courier New", "Liberation Mono"),
                                         ("Georgia", "Gelasio"), ("Segoe UI", "Selawik") })
            {
                CollectionAssert.Contains(BuiltinFontFallbackChains.GetFallbacks(pair.Item1), pair.Item2, pair.Item1);
            }
        }

        // -----------------------------------------------------------------------------------------
        // WebEmbedded
        // -----------------------------------------------------------------------------------------

        [TestMethod]
        public void WebEmbedded_EmbeddableRequestedFont_IsUsed()
        {
            using (var engine = CreateEngine())
            {
                RequireFont(engine, "Roboto");
                var resolution = engine.ResolveWebFont("Roboto", FontSubFamily.Regular, FontResolutionMode.WebEmbedded);
                Assert.AreEqual("Roboto", FamilyOf(resolution));
                Assert.IsFalse(resolution.UseMetrics);
            }
        }

        [TestMethod]
        public void WebEmbedded_RequestedFontMayNotBeEmbedded_FirstEmbeddableChainFontIsUsed()
        {
            using (var engine = CreateEngine(cfg =>
            {
                // Source Sans 3 has CFF outlines, which are not subsetted for web output.
                cfg.FontFallbacks["Roboto"] = new[] { "Not Installed", "Source Sans 3", "Open Sans" };
                cfg.OnFontEmbedding(info => info.FontName.StartsWith("Roboto") ? FontEmbeddingDecision.Skip : FontEmbeddingDecision.Default);
            }))
            {
                RequireFont(engine, "Roboto");
                RequireFont(engine, "Open Sans");
                var resolution = engine.ResolveWebFont("Roboto", FontSubFamily.Regular, FontResolutionMode.WebEmbedded);
                Assert.AreEqual("Open Sans", FamilyOf(resolution));
                Assert.IsFalse(resolution.UseMetrics);
            }
        }

        [TestMethod]
        public void WebEmbedded_NothingEmbeddable_ArchivoNarrow_EvenWithMetricsAlways()
        {
            using (var engine = CreateEngine(cfg => cfg.MetricsFallback = MetricsFallbackMode.Always))
            {
                var resolution = engine.ResolveWebFont("Calibri", FontSubFamily.Regular, FontResolutionMode.WebEmbedded);
                Assert.AreEqual("Archivo Narrow", FamilyOf(resolution));
                Assert.IsFalse(resolution.UseMetrics, "Serialized metrics are never used when fonts are embedded.");

                var shaper = engine.GetMeasurementShaper("Calibri", FontSubFamily.Regular, FontResolutionMode.WebEmbedded);
                Assert.IsTrue(shaper.HasGlyphIds, "The measurement shaper must be backed by the embedded font.");
            }
        }

        [TestMethod]
        public void WebEmbedded_CallbackRunsOncePerFont_AcrossMeasurementAndPlanning()
        {
            var calls = new Dictionary<string, int>();
            using (var engine = CreateEngine(cfg => cfg.OnFontEmbedding(info =>
            {
                calls.TryGetValue(info.FontName, out var n);
                calls[info.FontName] = n + 1;
                return FontEmbeddingDecision.Default;
            })))
            {
                RequireFont(engine, "Roboto");
                engine.GetMeasurementShaper("Roboto", FontSubFamily.Regular, FontResolutionMode.WebEmbedded);

                var planner = new WebFontSubsetPlanner(engine, true);
                planner.AddText("Roboto", FontSubFamily.Regular, "Hello");
                planner.Build();

                Assert.IsTrue(calls.Count > 0);
                foreach (var kvp in calls)
                    Assert.AreEqual(1, kvp.Value, "Callback called more than once for " + kvp.Key);
            }
        }

        // -----------------------------------------------------------------------------------------
        // WebByName
        // -----------------------------------------------------------------------------------------

        [TestMethod]
        public void WebByName_InstalledFont_IsUsedEvenIfItMayNotBeEmbedded()
        {
            using (var engine = CreateEngine(cfg => cfg.OnFontEmbedding(info => info.FontName.StartsWith("Roboto") ? FontEmbeddingDecision.Skip : FontEmbeddingDecision.Default)))
            {
                RequireFont(engine, "Roboto");
                var resolution = engine.ResolveWebFont("Roboto", FontSubFamily.Regular, FontResolutionMode.WebByName);
                Assert.AreEqual("Roboto", FamilyOf(resolution));
                Assert.IsFalse(resolution.UseMetrics);
            }
        }

        [TestMethod]
        public void WebByName_MissingFont_UsesMetrics()
        {
            using (var engine = CreateEngine(cfg => cfg.MetricsFallback = MetricsFallbackMode.WhenFontMissing))
            {
                var resolution = engine.ResolveWebFont("Calibri", FontSubFamily.Regular, FontResolutionMode.WebByName);
                Assert.IsTrue(resolution.UseMetrics, "Calibri has serialized metrics and no font of its chain is installed.");
                Assert.IsNotNull(resolution.Font, "A font is still resolved for routing code points.");
                Assert.IsFalse(engine.GetMeasurementShaper("Calibri", FontSubFamily.Regular, FontResolutionMode.WebByName).HasGlyphIds);
            }
        }

        [TestMethod]
        public void WebByName_UserChainFont_ComesBeforeMetrics()
        {
            using (var engine = CreateEngine(cfg =>
            {
                cfg.MetricsFallback = MetricsFallbackMode.WhenFontMissing;
                cfg.FontFallbacks["Calibri"] = new[] { "Roboto" };
            }))
            {
                RequireFont(engine, "Roboto");
                var resolution = engine.ResolveWebFont("Calibri", FontSubFamily.Regular, FontResolutionMode.WebByName);
                Assert.AreEqual("Roboto", FamilyOf(resolution));
                Assert.IsFalse(resolution.UseMetrics);
            }
        }

        [TestMethod]
        public void WebByName_MetricsDisabled_LastResortIsUsed()
        {
            using (var engine = CreateEngine(cfg => cfg.MetricsFallback = MetricsFallbackMode.Disabled))
            {
                var resolution = engine.ResolveWebFont("Calibri", FontSubFamily.Regular, FontResolutionMode.WebByName);
                Assert.AreEqual("Archivo Narrow", FamilyOf(resolution));
                Assert.IsFalse(resolution.UseMetrics);
            }
        }

        [TestMethod]
        public void WebByName_LookAlikeChainFont_ComesAfterMetrics()
        {
            // Verdana has serialized metrics; DejaVu Sans is in its chain but is not metric-compatible.
            using (var engine = CreateEngine(cfg => cfg.MetricsFallback = MetricsFallbackMode.WhenFontMissing))
            {
                RequireFont(engine, "DejaVu Sans");
                var resolution = engine.ResolveWebFont("Verdana", FontSubFamily.Regular, FontResolutionMode.WebByName);
                Assert.IsTrue(resolution.UseMetrics, "The metrics of Verdana must win over a look-alike.");
                Assert.AreEqual("DejaVu Sans", FamilyOf(resolution), "The look-alike is still used to route code points.");
            }
        }

        // -----------------------------------------------------------------------------------------
        // Default is unchanged
        // -----------------------------------------------------------------------------------------

        [TestMethod]
        public void Default_SameShaperAsWithoutMode()
        {
            using (var engine = CreateEngine())
            {
                RequireFont(engine, "Roboto");
                Assert.AreSame(
                    engine.GetMeasurementShaper("Roboto", FontSubFamily.Regular),
                    engine.GetMeasurementShaper("Roboto", FontSubFamily.Regular, FontResolutionMode.Default));
            }
        }

        [TestMethod]
        public void Modes_AreCachedSeparately()
        {
            using (var engine = CreateEngine(cfg => cfg.MetricsFallback = MetricsFallbackMode.WhenFontMissing))
            {
                var byName = engine.GetMeasurementShaper("Calibri", FontSubFamily.Regular, FontResolutionMode.WebByName);
                var embedded = engine.GetMeasurementShaper("Calibri", FontSubFamily.Regular, FontResolutionMode.WebEmbedded);
                Assert.AreNotSame(byName, embedded);
                Assert.IsFalse(byName.HasGlyphIds);
                Assert.IsTrue(embedded.HasGlyphIds);
            }
        }
    }
}
