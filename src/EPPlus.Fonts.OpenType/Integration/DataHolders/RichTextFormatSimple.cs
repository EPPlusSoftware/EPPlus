using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EPPlus.Fonts.OpenType.Integration.DataHolders
{
    /// <summary>
    /// Defaults class mainly intended for Cells
    /// </summary>
    public class RichTextFormatSimple : RichTextFormatBase, IRichTextFormatSimple, ITextCharacterLayout
    {
        public RichTextFormatSimple() : base()
        {

        }

        public RichTextFormatSimple(string text, string fontFamily, float size, bool bold = false, bool italic = false) : base(text, fontFamily, size, bold, italic)
        {

        }

        public bool SubScript { get; set; } = false;

        public bool SuperScript { get; set; } = false;

        public int UnderlineType { get; set; } = -1;

        public int StrikeType { get; set; } = -1;

        public int Capitalization { get; set; } = -1;
        /// <summary>
        /// Points added after each character, see <see cref="ITextCharacterLayout.Spacing"/>.
        /// </summary>
        public double Spacing { get; set; } = 0d;
        /// <summary>
        /// Lowercase letters are drawn as small capitals, see <see cref="ITextCharacterLayout.SmallCaps"/>.
        /// The text itself keeps its case.
        /// </summary>
        public bool SmallCaps { get; set; } = false;

        public Color UnderlineColor { get; set; }

        public Color FontColor { get; set; }
    }
}
