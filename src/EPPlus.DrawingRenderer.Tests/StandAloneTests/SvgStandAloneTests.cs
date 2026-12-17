using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.SvgItem;
using EPPlus.DrawingRenderer.RenderItems.SvgPresets;
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Export.ImageRenderer.RenderItems.SvgItem;
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlus.Fonts.OpenType;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlus.Graphics.Primitives;
using EPPlus.Graphics.TransformPrimitives;
using EPPlusImageRenderer;
using OfficeOpenXml.Drawing.Renderer.Chart.ChartTypeDrawers;
using OfficeOpenXml.Interfaces.Fonts;
using System.Drawing;
using System.Text;
using static OfficeOpenXml.Drawing.OleObject.Structures.OleObjectDataStructures;

namespace EPPlus.Export.ImageRenderer.Tests.DrawingShapeRenderer
{
    [TestClass]
    public class SvgStandAloneTests : TestBase
    {        
        public SvgStandAloneTests()
        {
#if (Core)            
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
#endif
        }
        private GroupRenderItem GenerateShapeRenderer()
        {
            BoundingBox bounds = new BoundingBox(0, 0, 500, 500);
            StringBuilder sb = new StringBuilder();
            var svgShapeRenderer = new SvgShapeRenderer(bounds, sb, new SvgRenderOptions());

            svgShapeRenderer.Bounds.Width = 500;
            svgShapeRenderer.Bounds.Height = 500;

            var baseGroup = new GroupRenderItem(bounds);

            var background = new RectRenderItem(baseGroup);

            background.Width = bounds.Width;
            background.Height = bounds.Height;
            background.Style.FillColor = "aliceBlue";

            return baseGroup;
        }

        private GroupRenderItem GenerateGroupRenderItem()
        {
            BoundingBox bounds = new BoundingBox(0, 0, 500, 500);

            var baseGroup = new GroupRenderItem(bounds);
            baseGroup.Width = bounds.Width;
            baseGroup.Height = bounds.Height;

            var background = new RectRenderItem(baseGroup);

            background.Width = bounds.Width;
            background.Height = bounds.Height;
            background.Style.FillColor = "aliceBlue";

            //baseGroup.AddChildItem(background);
            return baseGroup;
        }

        private void GenerateSvgFile(string fileName, BoundingBox bounds, params Transform[] items)
        {

            StringBuilder sb = new StringBuilder();
            var renderOptions = new SvgRenderOptions();
            //renderOptions.Width = (int)Math.Round(bounds.Width.PointToPixel());
            //renderOptions.Height = (int)Math.Round(bounds.Height.PointToPixel());

            var svgShapeRenderer = new SvgShapeRenderer(bounds, sb, renderOptions);

            List<Transform> renderItems = items.ToList();
            svgShapeRenderer.Render(renderItems);

            var svg = sb.ToString();

            SaveTextFileToWorkbook($"svg\\{fileName}.svg", svg);
        }

        [TestMethod]
        public void SvgRectTest()
        {
            var baseGroup = GenerateShapeRenderer();
            GenerateSvgFile("rectStandAlone", baseGroup, baseGroup);
        }

        [TestMethod]
        public void SvgTextRun()
        {
            var baseGroup = GenerateShapeRenderer();

            var rt = new RichTextFormatSimple();
            rt.Text = "My text";
            rt.UnderlineType = 1;
            rt.FontColor = System.Drawing.Color.Black;
            rt.Family = "Archivo Narrow";
            rt.SubFamily = OfficeOpenXml.Interfaces.Fonts.FontSubFamily.Regular;
            rt.Size = 12f;

            var textRun = new SvgTextRunRenderItem(baseGroup, rt, rt.Text, true);

            //Add size of text since svg renders text upwards from the start point.
            textRun.YPosition = rt.Size;

            GenerateSvgFile("textRunStandAlone", baseGroup, baseGroup);
        }

        private void GenerateTextBodyFile(string fileName, GroupRenderItem baseGroup, SvgTextBodyRenderItem textBody)
        {
            StringBuilder sb = new StringBuilder();
            var options = new SvgRenderOptions();
            var svgShapeRenderer = new SvgShapeRenderer(baseGroup, sb, options);

            var background = new RectRenderItem(baseGroup);

            background.Width = baseGroup.Width;
            background.Height = baseGroup.Height;
            background.Style.FillColor = "aliceBlue";

            baseGroup.AddChildItem(textBody);
            baseGroup.AddChildItem(background);

            var items = new List<Transform>() { baseGroup };

            svgShapeRenderer.Render(items);

            var svg = sb.ToString();


            SaveTextFileToWorkbook($"svg\\{fileName}.svg", svg);
        }


        private SvgTextBodyRenderItem GenerateTextBody(GroupRenderItem baseGroup)
        {
            var engine = new OpenTypeFontEngine(x => 
            { 
                x.SearchSystemDirectories = true;
            });
            if (engine.GetFontAvailability("Aptos Narrow") == FontAvailability.NotFound)
            {
                Assert.Inconclusive("Font not found. This is expected behaviour on web.");
            }

            var renderContext = new RenderContext(() => engine);
            var textBody = new SvgTextBodyRenderItem(renderContext, baseGroup, true);
            //Aptos Narrow is Default font for a text that does not define its own font'
            //As we do not have it, this fallbacks to archivo narrow and then to Old Metrics for Aptos
            var paragraph = textBody.AddParagraph("Hello");

            paragraph.AddText(" There");

            var rtItem = new RichTextFormatSimple("Second paragraph", "Archivo Narrow", 16f, true);
            rtItem.FontColor = Color.DarkGreen;
            var para2 = textBody.AddParagraph(rtItem);

            //textBody.AddChildItem(paragraph);
            //textBody.AddChildItem(para2);

            //baseGroup.AddChildItem(textBody);

            return textBody;
        }

        [TestMethod]
        public void SvgTextBodyTest()
        {
            var baseGroup = GenerateGroupRenderItem();
            var textBody = GenerateTextBody(baseGroup);
            GenerateSvgFile("standAloneTextBody", baseGroup, baseGroup);
        }

        [TestMethod]
        public void SvgTextBodyTestCenterAlignmentGenerated()
        {
            var baseGroup = GenerateGroupRenderItem();

            var textBody = GenerateTextBody(baseGroup);
            textBody.Paragraphs[0].AddText(" a\r\n new day beckons");
            textBody.Paragraphs[0].HorizontalAlignment = RenderItems.Shared.TextAlignment.Center;

            textBody.Paragraphs[1].HorizontalAlignment = RenderItems.Shared.TextAlignment.Center;
            textBody.Paragraphs[1].AddText("\r\n What fun, what fun!");

            //Text was added to the paragraph above the last paragraph
            //We must re-calculate where the next paragraph should be placed
            textBody.RecalculateParagraphs();
            textBody.ApplyAutoSize();

            double delta = 0.001;

            //new day beckons is the largest line in the centered paragraph[0]
            //Assert that the first line has been centered appropriately
            Assert.AreEqual(9.890869140625d, textBody.Paragraphs[0].Runs[0].Left, delta);
            Assert.AreEqual(33.142333984375d, textBody.Paragraphs[0].Runs[1].Left, delta);
            Assert.AreEqual(59.509033203125d, textBody.Paragraphs[0].Runs[2].Left, delta);
            Assert.AreEqual(0d, textBody.Paragraphs[0].Runs[3].Left);

            Assert.AreEqual(5.08, textBody.Paragraphs[1].Runs[0].Left, delta);
            Assert.AreEqual(0d, textBody.Paragraphs[1].Runs[1].Left);

            //Assert that the second paragraph has been moved correctly
            Assert.AreEqual(26.85546875d, textBody.Paragraphs[1].Top);
            GenerateSvgFile("textBodyAlignCenter", baseGroup, baseGroup);
        }
        [TestMethod]
        public void SvgTextBodyTestRightAlignmentGenerated()
        {
            var baseGroup = GenerateGroupRenderItem();

            var textBody = GenerateTextBody(baseGroup);
            textBody.Paragraphs[0].AddText(" a\r\n new day beckons");
            textBody.Paragraphs[0].HorizontalAlignment = RenderItems.Shared.TextAlignment.Right;


            textBody.Paragraphs[1].HorizontalAlignment = RenderItems.Shared.TextAlignment.Right;
            textBody.Paragraphs[1].AddText("\r\n What fun, what fun!");

            //Text was added to the paragraph above the last paragraph
            //We must re-calculate where the next paragraph should be placed
            textBody.RecalculateParagraphs();
            textBody.ApplyAutoSize();

            double delta = 0.001;

            //Assert that the first line has been aligned correctly
            Assert.AreEqual(19.78173828125d, textBody.Paragraphs[0].Runs[0].Left, delta);
            Assert.AreEqual(43.033203125d, textBody.Paragraphs[0].Runs[1].Left, delta);
            Assert.AreEqual(69.39990234375d, textBody.Paragraphs[0].Runs[2].Left, delta);
            Assert.AreEqual(0d, textBody.Paragraphs[0].Runs[3].Left);

            Assert.AreEqual(10.16d, textBody.Paragraphs[1].Runs[0].Left, delta);
            Assert.AreEqual(0d, textBody.Paragraphs[1].Runs[1].Left);

            GenerateSvgFile("textBodyAlignRight", baseGroup, baseGroup);
        }

        [TestMethod]
        public void SvgTextBodyVerticalAlignmentGenerated()
        {
            var baseGroup = GenerateGroupRenderItem();

            var textBody = GenerateTextBody(baseGroup);
            textBody.Paragraphs[0].AddText(" a\r\n new day beckons");
            textBody.Paragraphs[1].AddText("\r\n What fun, what fun!");

            //Text was added to the paragraph above the last paragraph
            //We must re-calculate where the next paragraph should be placed
            textBody.RecalculateParagraphs();
            textBody.ApplyAutoSize();

            textBody.AutoSize = false;
            textBody.Height = 500;

            textBody.Top = 0;
            textBody.VerticalAlignment = TextAnchoringType.Center;
            textBody.Top = textBody.GetAlignmentVertical();

            double delta = 0.001;

            GenerateSvgFile("textBodyAlignVCenter", baseGroup, baseGroup);

            //This appears to be entirely accurate when comparing to excel
            Assert.AreEqual(215.02026414871216, textBody.Top, delta);
            //This is our old expected value.
            //Assert.AreEqual(180.04052829742432d, textBody.Top, delta);
            //Interestingly 500/2 = 250
            //and 250 - 35 = 215 
            //And 215 - 35 = 180
            //Seems we may have been adjusting for something by taking the full height of the text rather than just half.
            //Possibly this is now handled by the y of the first tSpan
        }

        [TestMethod]
        public void SvgTextBodyVerticalAlignmentBottomGenerated()
        {
            var baseGroup = GenerateGroupRenderItem();

            var textBody = GenerateTextBody(baseGroup);
            textBody.Paragraphs[0].AddText(" a\r\n new day beckons");
            textBody.Paragraphs[1].AddText("\r\n What fun, what fun!");

            //Text was added to the paragraph above the last paragraph
            //We must re-calculate where the next paragraph should be placed
            textBody.RecalculateParagraphs();
            textBody.ApplyAutoSize();

            textBody.AutoSize = false;
            textBody.Height = 500;

            textBody.Top = 0;
            textBody.VerticalAlignment = TextAnchoringType.Bottom;
            textBody.Top = textBody.GetAlignmentVertical();

            double delta = 0.001;
            Assert.AreEqual(430.04052829742432d, textBody.Top, delta);

            GenerateSvgFile("textBodyAlignVBottom", baseGroup, baseGroup);
        }

        private TextContainer GenerateTextBox(out GroupRenderItem group)
        {
            group = GenerateGroupRenderItem();

            var engine = new OpenTypeFontEngine(x => x.SearchSystemDirectories = true);
            var rc = new RenderContext(() => engine);
            var textbox = new TextContainer(group, rc);

            if (engine.GetFontAvailability("Aptos Narrow") == FontAvailability.NotFound)
            {
                Assert.Inconclusive("Font not found. This is expected behaviour on web.");
            }

            group.Width = 500d;
            group.Height = 500d;

            textbox.TextBody = new SvgTextBodyRenderItem(rc, group, true);

            var paragraph = textbox.TextBody.AddParagraph("Hello");

            paragraph.AddText(" There");

            var rtItem = new RichTextFormatSimple("Second paragraph", "Archivo Narrow", 16f, true);
            rtItem.FontColor = Color.DarkGreen;
            var para2 = textbox.TextBody.AddParagraph(rtItem);

            textbox.Rectangle.Style.FillColor = "#F9F6C4";

            return textbox;
        }

        [TestMethod]
        public void BasicTextBox()
        {
            var textbox = GenerateTextBox(out GroupRenderItem group);

            double delta = 0.001;

            Assert.AreEqual(115.2d, textbox.BoxWidth, delta, $"textbox.BoxWidth was {textbox.BoxWidth}, not 107.952 as expected");
            Assert.AreEqual(34.979735851287842d, textbox.BoxHeight, delta, $"textbox.BoxHeight was {textbox.BoxHeight}, not 34.978 as expected");

            GenerateSvgFile("BasicTextBox", group, group);
        }

        [TestMethod]
        public void TextBoxWithMargins()
        {
            var textbox = GenerateTextBox(out GroupRenderItem group);

            double delta = 0.001;

            textbox.LeftMargin = 10d;
            textbox.TopMargin = 10d;


            //Assert local position unchanged
            Assert.AreEqual(0d, textbox.TextBody.Left);
            Assert.AreEqual(0d, textbox.TextBody.Top);

            //Assert global position changed
            Assert.AreEqual(10d, textbox.TextBody.Position.X);
            Assert.AreEqual(10d, textbox.TextBody.Position.Y);

            //Assert width and height changed by margins
            Assert.AreEqual(125.2, textbox.BoxWidth, delta);
            Assert.AreEqual(44.979735851287842d, textbox.BoxHeight, delta);


            GenerateSvgFile("MarginTextBox", group, group);
        }


        [TestMethod]
        public void TextBoxWithAllMargins()
        {
            var textbox = GenerateTextBox(out GroupRenderItem group);

            double delta = 0.001;

            textbox.LeftMargin = 10d;
            textbox.TopMargin = 10d;
            textbox.RightMargin = 10d;
            textbox.BottomMargin = 10d;


            GenerateSvgFile("AllMarginsTextBox", group, group);

            //Assert width and height changed by margins
            Assert.AreEqual(135.2d, textbox.BoxWidth, delta);
            Assert.AreEqual(54.979735851287842d, textbox.BoxHeight, delta);
        }

        [TestMethod]
        public void TextContainerWithAllMarginsRotated()
        {
            var textbox = GenerateTextBox(out GroupRenderItem group);

            double delta = 0.001;

            textbox.LeftMargin = 10d;
            textbox.TopMargin = 10d;
            textbox.RightMargin = 10d;
            textbox.BottomMargin = 10d;

            textbox.InnerRotationAnchor = RotationAnchor.Middle;
            textbox.SetRotationPointToCenterOfGroup(90);
            textbox.InnerRotation = 45;


            GenerateSvgFile("AllMarginsTextContainerRotated", group, group);

            //Assert width and height changed by margins
            Assert.AreEqual(135.2d, textbox.BoxWidth, delta);
            Assert.AreEqual(54.979735851287842d, textbox.BoxHeight, delta);
        }



        [TestMethod]
        public void TextContainerNewTest()
        {
            var textbox = GenerateTextBox(out GroupRenderItem group);

            double delta = 0.001;

            textbox.LeftMargin = 10d;
            textbox.TopMargin = 10d;
            textbox.RightMargin = 10d;
            textbox.BottomMargin = 10d;

            textbox.InnerRotationAnchor = RotationAnchor.Middle;
            textbox.InnerRotation = 20;


            GenerateSvgFile("AllMarginsTextContainerRotated", group, group);

            //Assert width and height changed by margins
            Assert.AreEqual(135.2d, textbox.BoxWidth, delta);
            Assert.AreEqual(54.979735851287842d, textbox.BoxHeight, delta);
        }

        /// <summary>
        /// TODO: Discuss. Should it really work like this?
        /// There IS an argument to be made that margin should BE textbody position
        /// At the same time then positioning in accordance with vertical aligment then becomes difficult
        /// And might affect the margin
        /// </summary>
        [TestMethod]
        public void TextBoxWithAllMarginsANDTextbodyChanged()
        {
            var textbox = GenerateTextBox(out GroupRenderItem group);

            double delta = 0.001;

            textbox.TextBody.AutoSize = true;

            textbox.TextBody.Left = 15d;
            textbox.TextBody.Top = 15d;

            textbox.LeftMargin = 10d;
            textbox.TopMargin = 10d;
            textbox.RightMargin = 10d;
            textbox.BottomMargin = 10d;


            //Assert width and height changed by margins and textbody
            Assert.AreEqual(150.2d, textbox.BoxWidth, delta);
            Assert.AreEqual(69.979735851287842d, textbox.BoxHeight, delta);

            GenerateSvgFile("TextAnchor_TextBox", group, group);
        }

        [TestMethod]
        public void CreatePieSlice()
        {
            var baseGroup = GenerateGroupRenderItem();

            baseGroup.Width = 500d;
            baseGroup.Height = 500d;

            var pTrans = new PieTransform(75d);
            pTrans.GenerateSlicesAndClearPrevious(new List<double>() { 0.3333, 0.3333, 0.3333 });

            var translationGroup = new GroupRenderItem(baseGroup);
            translationGroup.Left = 250;
            translationGroup.Top = 250;

            for (int i = 0; i< pTrans.Slices.Count(); i++)
            {
                var pieSliceSimple = new PieSliceSimple(pTrans.Slices[i], pTrans);
                pieSliceSimple.ImportPathData(translationGroup, i);
            }

            GenerateSvgFile("SinglePieSlice", baseGroup, baseGroup);
        }

        [TestMethod]
        public void CreateTextContainerBasic()
        {
            SvgCanvas canvas = new SvgCanvas(400, 400);

            var engine = new OpenTypeFontEngine(x => x.SearchSystemDirectories = true);
            TextContainer container = new TextContainer(canvas, new RenderContext(() => engine));

            container.AddText("My Text");
            var rtItem = new RichTextFormatSimple("Second paragraph", "Archivo Narrow", 16f, true);
            rtItem.FontColor = Color.DarkGreen;
            container.AddRichText(rtItem);

            string fileName = "SvgStandAlone_TextContainerBasic";

            container.Left += 150;
            container.Top += 150;

            container.InnerRotation = 45d;

            SaveTextFileToWorkbook($"svg\\{fileName}.svg", canvas.RenderSvgString());

            container.InnerRotation = 85d;

            SaveTextFileToWorkbook($"svg\\{fileName}_85.svg", canvas.RenderSvgString());

            container.InnerRotation = 90d;
            SaveTextFileToWorkbook($"svg\\{fileName}_{container.InnerRotation}.svg", canvas.RenderSvgString());

            container.InnerRotation = 90d+45;
            SaveTextFileToWorkbook($"svg\\{fileName}_{container.InnerRotation}.svg", canvas.RenderSvgString());

            container.InnerRotation = 180d;
            SaveTextFileToWorkbook($"svg\\{fileName}_{container.InnerRotation}.svg", canvas.RenderSvgString());

            container.InnerRotation = 180d + 45;
            SaveTextFileToWorkbook($"svg\\{fileName}_{container.InnerRotation}.svg", canvas.RenderSvgString());

            container.InnerRotation = 180d + 90;
            SaveTextFileToWorkbook($"svg\\{fileName}_{container.InnerRotation}.svg", canvas.RenderSvgString());


            container.InnerRotation = 270d + 45;
            SaveTextFileToWorkbook($"svg\\{fileName}_{container.InnerRotation}.svg", canvas.RenderSvgString());


            container.InnerRotation = 360d;
            SaveTextFileToWorkbook($"svg\\{fileName}_{container.InnerRotation}.svg", canvas.RenderSvgString());
        }
    }
}
