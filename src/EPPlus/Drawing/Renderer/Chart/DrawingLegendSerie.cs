/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using System;

namespace EPPlusImageRenderer.Svg
{
    internal class DrawingLegendSerie : DrawingLegendSeriesIcon
    {
        internal DrawingTextBody Textbox { get; set; }

        /// <summary>
        /// The vertical center of the legend key. A line key is positioned by its center, a rectangle by its top.
        /// </summary>
        internal double GetIconCenterY()
        {
            if (SeriesIcon is LineRenderItem line)
            {
                return line.Y1;
            }
            if (SeriesIcon is RectRenderItem rect)
            {
                return rect.Top + rect.Height / 2;
            }
            return SeriesIcon.Top;
        }

        /// <summary>
        /// The right edge of the legend entry text.
        /// </summary>
        internal double TextRight => Textbox.Left + Textbox.Width;

        /// <summary>
        /// Moves the whole entry (key, marker and text) when it is rendered. Used for legends with a manual layout.
        /// </summary>
        internal double OffsetX { get; set; }
        internal double OffsetY { get; set; }

        /// <summary>
        /// The bounds of the key and the text of the entry, in the coordinates of the legend.
        /// </summary>
        internal void GetEntryBounds(out double left, out double top, out double right, out double bottom)
        {
            left = top = double.MaxValue;
            right = bottom = double.MinValue;
            if (SeriesIcon is LineRenderItem line)
            {
                left = Math.Min(line.X1, line.X2);
                right = Math.Max(line.X1, line.X2);
                top = Math.Min(line.Y1, line.Y2);
                bottom = Math.Max(line.Y1, line.Y2);
            }
            else if (SeriesIcon is RectRenderItem rect)
            {
                left = rect.Left;
                top = rect.Top;
                right = rect.Left + rect.Width;
                bottom = rect.Top + rect.Height;
            }
            if (Textbox != null)
            {
                left = Math.Min(left, Textbox.Left);
                top = Math.Min(top, Textbox.Top);
                right = Math.Max(right, Textbox.Left + Textbox.Width);
                bottom = Math.Max(bottom, Textbox.Top + Textbox.Height);
            }
            if (left == double.MaxValue)
            {
                left = top = right = bottom = 0;
            }
        }

        internal void GetIconTopLeft(out double top, out double left)
        {
            if (SeriesIcon is LineRenderItem line)
            {
                top = line.Y1;
                left = line.X1;
            }
            else if (SeriesIcon is RectRenderItem rect)
            {
                top = rect.Top;
                left = rect.Left;
            }
            else
            {
                top = SeriesIcon.Top;
                left = SeriesIcon.Left;
            }
        }
    }
}