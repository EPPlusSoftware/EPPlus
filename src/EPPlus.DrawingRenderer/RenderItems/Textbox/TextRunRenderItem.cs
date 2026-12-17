using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer.Utils;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Interfaces.RichText;
using System.Drawing;
using System.Text.RegularExpressions;

namespace EPPlus.Export.ImageRenderer.RenderItems.Shared
{
    /// <summary>
    /// Linestyle
    /// </summary>
    public enum eDrawingUnderLineType
    {
        /// <summary>
        /// Dashed
        /// </summary>
        Dash,
        /// <summary>
        /// Dashed, Thicker
        /// </summary>
        DashHeavy,
        /// <summary>
        /// Dashed Long
        /// </summary>
        DashLong,
        /// <summary>
        /// Long Dashed, Thicker
        /// </summary>
        DashLongHeavy,
        /// <summary>
        /// Double lines with normal thickness
        /// </summary>
        Double,
        /// <summary>
        /// Dot Dash
        /// </summary>
        DotDash,
        /// <summary>
        /// Dot Dash, Thicker
        /// </summary>
        DotDashHeavy,
        /// <summary>
        /// Dot Dot Dash
        /// </summary>
        DotDotDash,
        /// <summary>
        /// Dot Dot Dash, Thicker
        /// </summary>
        DotDotDashHeavy,
        /// <summary>
        /// Dotted
        /// </summary>
        Dotted,
        /// <summary>
        /// Dotted, Thicker
        /// </summary>
        DottedHeavy,
        /// <summary>
        /// Single line, Thicker
        /// </summary>
        Heavy,
        /// <summary>
        /// No underline
        /// </summary>
        None,
        /// <summary>
        /// Single line
        /// </summary>
        Single,
        /// <summary>
        /// A single wavy line
        /// </summary>
        Wavy,
        /// <summary>
        /// A double wavy line
        /// </summary>
        WavyDbl,
        /// <summary>
        /// A single wavy line, Thicker
        /// </summary>
        WavyHeavy,
        /// <summary>
        /// Underline just the words and not the spaces between them
        /// </summary>
        Words
    }
    /// <summary>
    /// BulletType of font strike
    /// </summary>
    public enum eDrawingStrikeType
    {
        /// <summary>
        /// Double-lined font strike
        /// </summary>
        Double,
        /// <summary>
        /// No font strike
        /// </summary>
        No,
        /// <summary>
        /// Single-lined font strike
        /// </summary>
        Single
    }
    public abstract class TextRunRenderItem : RenderItem
    {
        public override RenderItemType Type => RenderItemType.TextRun;

        public int OriginalRtIdx { get; private set; } = -1;

        protected string _originalText;
        public string CurrentText { get; set; }

        public IFontFormatBase _measurementFont { get; internal protected set; }
        protected bool _isFirstInParagraph;

        public double FontSizeInPixels { get; protected set; }

        public List<string> Lines { get;  set; }

        protected internal bool _isItalic = false;
        protected internal bool _isBold = false;
        protected internal eDrawingUnderLineType _underLineType = eDrawingUnderLineType.None;
        protected internal eDrawingStrikeType _strikeType = eDrawingStrikeType.No;
        protected internal Color _underlineColor;
        protected internal double _baseline;

        /// <summary>
        /// Points added after each character, as the text was measured with. See <see cref="ITextCharacterLayout.Spacing"/>.
        /// </summary>
        protected internal double _characterSpacing;

        /// <summary>
        /// Lowercase letters are drawn as small capitals, as the text was measured. See <see cref="ITextCharacterLayout.SmallCaps"/>.
        /// </summary>
        protected internal bool _smallCaps;

        /// <summary>
        /// Takes the character spacing and small caps from the fragment the text of the run was
        /// measured with, so output draws the text with the measured widths. Null clears both.
        /// </summary>
        internal void ImportCharacterLayout(ITextCharacterLayout layout)
        {
            _characterSpacing = layout != null ? layout.Spacing : 0D;
            _smallCaps = layout != null && layout.SmallCaps;
        }

        public double YPosition { get; set; }
        public double ClippingHeight { get; protected set; } = double.NaN;
        public TextRunRenderItem(BoundingBox parent) : base(parent)
        {
            Name = "TextRun";
        }

        public TextRunRenderItem(BoundingBox parent, string text, int origRtIdx) : base(parent)
        {
            Name = "TextRun";
            CurrentText = text;
            OriginalRtIdx = origRtIdx;
        }

        public void ImportFontData(IFontFormatBase font)
        {
            InitializeBase(font);
        }

        public void ImportRichTextData(IRichTextFormatSimple rt)
        {
            InitializeBase(rt);
            Style.FillColor = "#" + rt.FontColor.To6CharHexStringImage();
            _underLineType = (int)rt.UnderlineType == -1 ? eDrawingUnderLineType.None : (eDrawingUnderLineType)rt.UnderlineType;
            _underlineColor = rt.UnderlineColor;
        }

        public void ImportRichTextData(IRichTextFormatDrawing rt)
        {
            InitializeBase(rt);
            Style.FillColor = "#" + rt.FontColor.To6CharHexStringImage();
            _baseline = rt.Baseline;
            _strikeType = (int)rt.StrikeType == -1 ? eDrawingStrikeType.No : rt.StrikeType;
            _underLineType = (int)rt.UnderlineType == -1 ? eDrawingUnderLineType.None : rt.UnderlineType;
        }

        internal protected void InitializeBase(IFontFormatBase font)
        {
            //Should be ascent-only?
            Height = font.Size;
            FontSizeInPixels = ((double)font.Size).PointToPixel(true);
            //Copy, as callers pass shared instances (e.g. the paragraph default font) and the
            //run adjusts its own size for sub- and superscript.
            _measurementFont = new FontFormatBase(font.Family, font.SubFamily, font.Size);
            _isBold = font.SubFamily.HasFlag(FontSubFamily.Bold) || font.SubFamily.HasFlag(FontSubFamily.BoldItalic);
            _isItalic = font.SubFamily.HasFlag(FontSubFamily.Italic) || font.SubFamily.HasFlag(FontSubFamily.BoldItalic);
        }

        /// <summary>
        /// Initialization for the two lower constructors
        /// Not a Initialize() method since compiler warns of un-initalized variables if you do.
        /// </summary>
        /// <param name="parent"></param>
        /// <param name="origText"></param>
        /// <param name="currentText"></param>
        /// <param name="font"></param>
        private TextRunRenderItem(BoundingBox parent, string origText, string currentText, IFontFormatBase font) : base(parent)
        {
            Name = "TextRun";

            //possibly no longer neccesary
            _originalText = origText;

            CurrentText = currentText;

            //Should be ascent-only?
            Height = font.Size;

            //Possibly no longer neccesary
            Lines = Regex.Split(CurrentText, "\r\n|\r|\n").ToList();

            FontSizeInPixels = ((double)font.Size).PointToPixel(true);

            _measurementFont = font;
            _isFirstInParagraph = true;
        }

        public TextRunRenderItem(BoundingBox parent, IFontFormatBase font, string displayText) 
            : this(parent, displayText, displayText, font)
        {
            ////Dash is default but we know there is no underline in our input here
            //_underLineType = UnderLineType.None;
        }
        public TextRunRenderItem(BoundingBox parent, string text, IFontFormatBase font, string displayText) 
            : this(parent, text, string.IsNullOrEmpty(displayText) ? text : displayText, font)
        {
        }

        internal protected void CalculateClippingHeightFromTextBodyParent()
        {
            //To get clipping height we need to get the textbody bounds
            if (Parent != null && Parent.Parent != null && Parent.Parent.Parent != null)
            {
                ClippingHeight = Parent.Parent.Parent.Position.Y + Parent.Parent.Parent.Size.Y;
            }
        }
    }
}
