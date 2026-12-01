/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  10/07/2025         EPPlus Software AB           EPPlus.Fonts.OpenType 1.0
 *************************************************************************************************/
using EPPlus.Export.Pdf.Enums;
using EPPlus.Export.Pdf.Helpers;
using EPPlus.Export.Pdf.Layout;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfBorderRenderer
    {
        private PdfCellBorderData Top;
        private PdfCellBorderData Bottom;
        private PdfCellBorderData Left;
        private PdfCellBorderData Right;
        private PdfCellBorderData DiagonalUp;
        private PdfCellBorderData DiagonalDown;
        private readonly double X;
        private readonly double Y;
        private readonly string Name;
        private readonly bool IsMerged;
        private MergedCellDrawInfo info;
        private readonly double Width;
        private readonly double Height;

        public PdfBorderRenderer(PdfCellBorderLayout cell)
        {
            IsMerged = cell.IsMerged;
            info = cell.MergedCellInfo;
            X = cell.LocalPosition.X;
            Y = cell.LocalPosition.Y;
            Width = cell.Size.X;
            Height = cell.Size.Y;
            Name = cell.Name;
            Top = cell.BorderData.Top;
            Bottom = cell.BorderData.Bottom;
            Left = cell.BorderData.Left;
            Right = cell.BorderData.Right;
            DiagonalUp = cell.BorderData.DiagonalUp;
            DiagonalDown = cell.BorderData.DiagonalDown;
        }

        public bool HasBorder()
        {
            if (Top != null) return true;
            if (Bottom != null) return true;
            if (Left != null) return true;
            if (Right != null) return true;
            if (DiagonalUp != null) return true;
            if (DiagonalDown != null) return true;
            return false;
        }

        public void RenderBorder(PdfContentStream contentStream)
        {
            if (Top != null) RenderBorder(contentStream, Top);
            if (Bottom != null) RenderBorder(contentStream, Bottom);
            if (Left != null) RenderBorder(contentStream, Left);
            if (Right != null) RenderBorder(contentStream, Right);
            if (DiagonalUp != null) RenderBorder(contentStream, DiagonalUp);
            if (DiagonalDown != null) RenderBorder(contentStream, DiagonalDown);
        }

        private void RenderBorder(PdfContentStream contentStream, PdfCellBorderData border)
        {
            double x1 = X, y1 = Y, x2 = X, y2 = Y;
            switch (border.LineType)
            {
                case LineType.Top:
                    x1 = X;
                    y1 = Y + Height;
                    x2 = X + Width;
                    y2 = Y + Height;
                    break;
                case LineType.Bottom:
                    x1 = X;
                    y1 = Y;
                    x2 = X + Width;
                    y2 = Y;
                    break;
                case LineType.Left:
                    x1 = X;
                    y1 = Y;
                    x2 = X;
                    y2 = Y + Height;
                    break;
                case LineType.Right:
                    x1 = X + Width;
                    y1 = Y;
                    x2 = X + Width;
                    y2 = Y + Height;
                    break;
                case LineType.DiagonalUp:
                    if (IsMerged)
                    {
                        x1 = info.X;
                        y1 = info.Y - info.Height;
                        x2 = info.X + info.Width;
                        y2 = info.Y;
                    }
                    else
                    {
                        x1 = X;
                        y1 = Y;
                        x2 = X + Width;
                        y2 = Y + Height;
                    }
                    break;
                case LineType.DiagonalDown:
                    if (IsMerged)
                    {
                        x1 = info.X;
                        y1 = info.Y;
                        x2 = info.X + info.Width;
                        y2 = info.Y - info.Height;
                    }
                    else
                    {
                        x1 = X;
                        y1 = Y + Height;
                        x2 = X + Width;
                        y2 = Y;
                    }
                    break;
            }
            if (border.IsHeading)
            {
                DrawBasicBorder(contentStream, border, PdfCellBorderData.OuterGridLine, PdfCellBorderData.NoDash);
                contentStream.AddCommand($"{x1.ToPdfStringF4()} {y1.ToPdfStringF4()} m");
                contentStream.AddCommand($"{x2.ToPdfStringF4()} {y2.ToPdfStringF4()} l");
                contentStream.AddCommand("S");
                return;
            }
            switch (border.BorderStyle)
            {
                case ExcelBorderStyle.None:
                    return;
                case ExcelBorderStyle.Hair:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Hair, PdfCellBorderData.NoDash);
                    break;
                case ExcelBorderStyle.Dotted:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Small, PdfCellBorderData.Dotted);
                    break;
                case ExcelBorderStyle.DashDot:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Small, PdfCellBorderData.DashDot);
                    break;
                case ExcelBorderStyle.Thin:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Thin, PdfCellBorderData.NoDash);
                    break;
                case ExcelBorderStyle.DashDotDot:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Small, PdfCellBorderData.DashDotDot);
                    break;
                case ExcelBorderStyle.Dashed:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Small, PdfCellBorderData.Dashed);
                    break;
                case ExcelBorderStyle.MediumDashDotDot:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Medium, PdfCellBorderData.MediumDashDotDot);
                    break;
                case ExcelBorderStyle.MediumDashed:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Medium, PdfCellBorderData.MediumDashed);
                    break;
                case ExcelBorderStyle.MediumDashDot:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Medium, PdfCellBorderData.MediumDashDot);
                    break;
                case ExcelBorderStyle.Thick:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Thick, PdfCellBorderData.NoDash);
                    break;
                case ExcelBorderStyle.Medium:
                    DrawBasicBorder(contentStream, border, PdfCellBorderData.Medium, PdfCellBorderData.NoDash);
                    break;
                case ExcelBorderStyle.SlantDashDot:
                    DrawSlantDashDotBorder(contentStream, border, x1, y1, x2, y2);
                    return;
                case ExcelBorderStyle.Double:
                    DrawDoubleBorder(contentStream, border, x1, y1, x2, y2);
                    return;
            }
            contentStream.AddCommand($"{x1.ToPdfStringF4()} {y1.ToPdfStringF4()} m");
            contentStream.AddCommand($"{x2.ToPdfStringF4()} {y2.ToPdfStringF4()} l");
            contentStream.AddCommand("S");
        }

        private void DrawBasicBorder(PdfContentStream contentStream, PdfCellBorderData border, double width, string dash)
        {
            contentStream.AddCommand(border.BorderColor.ToStrokeCommand());
            contentStream.AddCommand($"{width.ToPdfString()} w");
            contentStream.AddCommand(border.BorderStyle == ExcelBorderStyle.Dotted ? "1 J" : "0 J");
            contentStream.AddCommand(dash);
        }

        private void DrawDoubleBorder(PdfContentStream contentStream, PdfCellBorderData border, double x1, double y1, double x2, double y2)
        {
            var ix1 = x1; var ix2 = x2; var iy1 = y1; var iy2 = y2;
            var ox1 = x1; var ox2 = x2; var oy1 = y1; var oy2 = y2;
            var DiagonalUpFactor = 0d;
            var DiagonalDownFactor = 0d;
            const double G = PdfCellBorderData.DoubleOffset;
            bool mStart = border.PerpAtStart;
            bool mEnd = border.PerpAtEnd;
            if (border.LineType == LineType.Top)
            {
                iy1 = y1 - G; iy2 = y2 - G;
                if (mStart) ix1 = x1 + G;
                if (mEnd) ix2 = x2 - G;
                bool multiColMerge = IsMerged && info.Width > Width + 0.5d;
                if (!multiColMerge)
                {
                    if (DiagonalUp.BorderStyle != ExcelBorderStyle.None) ix2 = x2 - 4.87d;
                    if (DiagonalDown.BorderStyle != ExcelBorderStyle.None) ix1 = x1 + 4.87d;
                }
                oy1 = y1 + G; oy2 = y2 + G;
                ox1 = border.CutOuterAtStart ? x1 + G : (mStart ? x1 - G : ox1);
                ox2 = border.CutOuterAtEnd ? x2 - G : (mEnd ? x2 + G : ox2);
                if (border.NeighborDiagAtStart) ox1 = x1 + 4.87d;
                if (border.NeighborDiagAtEnd) ox2 = x2 - 4.87d;
            }
            if (border.LineType == LineType.Bottom)
            {
                iy1 = y1 + G; iy2 = y2 + G;
                if (mStart) ix1 = x1 + G;
                if (mEnd) ix2 = x2 - G;
                if (DiagonalUp.BorderStyle != ExcelBorderStyle.None) ix1 = x1 + 4.87d;
                if (DiagonalDown.BorderStyle != ExcelBorderStyle.None) ix2 = x2 - 4.87d;
                oy1 = y1 - G; oy2 = y2 - G;
                ox1 = border.CutOuterAtStart ? x1 + G : (mStart ? x1 - G : ox1);
                ox2 = border.CutOuterAtEnd ? x2 - G : (mEnd ? x2 + G : ox2);
                if (border.NeighborDiagAtStart) ox1 = x1 + 4.87d;
                if (border.NeighborDiagAtEnd) ox2 = x2 - 4.87d;
            }
            else if (border.LineType == LineType.Left)
            {
                DiagonalUpFactor = 0.5d; DiagonalDownFactor = 0.5d;
                ix1 = x1 + G; ix2 = x2 + G;
                if (mEnd) iy2 = y2 - G;
                if (mStart) iy1 = y1 + G;
                bool multiRowMerge = IsMerged && info.Height > Height + 0.5d;
                if (!multiRowMerge)
                {
                    if (DiagonalUp.BorderStyle != ExcelBorderStyle.None) iy1 = y1 + G + DiagonalUpFactor;
                    if (DiagonalDown.BorderStyle != ExcelBorderStyle.None) iy2 = y2 - G - DiagonalDownFactor;
                }
                ox1 = x1 - G; ox2 = x2 - G;
                oy2 = border.CutOuterAtEnd ? y2 - G : (mEnd ? y2 + G : oy2);
                oy1 = border.CutOuterAtStart ? y1 + G : (mStart ? y1 - G : oy1);
                if (border.NeighborDiagAtStart) oy1 = y1 + G + 0.5d;
                if (border.NeighborDiagAtEnd) oy2 = y2 - G - 0.5d;
            }
            else if (border.LineType == LineType.Right)
            {
                DiagonalUpFactor = 0.5d; DiagonalDownFactor = 0.5d;
                ix1 = x1 - G; ix2 = x2 - G;
                if (mEnd) iy2 = y2 - G;
                if (mStart) iy1 = y1 + G;
                if (DiagonalUp.BorderStyle != ExcelBorderStyle.None) iy2 = y2 - G - DiagonalUpFactor;
                if (DiagonalDown.BorderStyle != ExcelBorderStyle.None) iy1 = y1 + G + DiagonalDownFactor;
                ox1 = x1 + G; ox2 = x2 + G;
                oy2 = border.CutOuterAtEnd ? y2 - G : (mEnd ? y2 + G : oy2);
                oy1 = border.CutOuterAtStart ? y1 + G : (mStart ? y1 - G : oy1);
                if (border.NeighborDiagAtStart) oy1 = y1 + G + 0.5d;
                if (border.NeighborDiagAtEnd) oy2 = y2 - G - 0.5d;
            }
            else if (border.LineType == LineType.DiagonalUp)
            {
                ix1 = x1 + 0.6d; ix2 = x2 - 4.87d; iy1 = y1 + 0.98d; iy2 = y2 - 0.765d;
                ox1 = x1 + 4.87d; ox2 = x2 - 0.6d; oy1 = y1 + 0.765d; oy2 = y2 - 0.98d;
            }
            else if (border.LineType == LineType.DiagonalDown)
            {
                ix1 = x1 + 0.6d; ix2 = x2 - 4.87d; iy1 = y1 - 0.98d; iy2 = y2 + 0.765d;
                ox1 = x1 + 4.87d; ox2 = x2 - 0.6d; oy1 = y1 - 0.765d; oy2 = y2 + 0.98d;
            }
            contentStream.AddCommand(border.BorderColor.ToStrokeCommand());
            contentStream.AddCommand($"{PdfCellBorderData.DoubleWidth.ToPdfString()} w");
            contentStream.AddCommand(border.BorderStyle != ExcelBorderStyle.Dotted ? (border.LineType == LineType.DiagonalUp || border.LineType == LineType.DiagonalDown ? "0 J" : "2 J") : "1 J");
            contentStream.AddCommand(PdfCellBorderData.NoDash);

            double idx = ix2 - ix1, idy = iy2 - iy1;
            double odx = ox2 - ox1, ody = oy2 - oy1;
            double iLen = System.Math.Sqrt(idx * idx + idy * idy);
            double oLen = System.Math.Sqrt(odx * odx + ody * ody);

            // Only split the line to leave the mid-gap when both segments have real length;
            // a zero-length (degenerate / zero-size cell) segment would divide by zero -> NaN operands.
            bool diagDoubleGap =
                (border.LineType == LineType.DiagonalUp || border.LineType == LineType.DiagonalDown)
                && DiagonalUp.BorderStyle != ExcelBorderStyle.None
                && DiagonalDown.BorderStyle != ExcelBorderStyle.None
                && iLen > 1e-6 && oLen > 1e-6;

            if (diagDoubleGap)
            {
                double ux = idx / iLen;
                double uy = idy / iLen;
                double midX = (ix1 + ix2) / 2.0;
                double midY = (iy1 + iy2) / 2.0;
                double leftDist = 0.25;
                double rightDist = 2.15;
                double xA = midX - leftDist * ux;
                double yA = midY - leftDist * uy;
                double xB = midX + rightDist * ux;
                double yB = midY + rightDist * uy;
                contentStream.AddCommand($"{ix1.ToPdfStringF4()} {iy1.ToPdfStringF4()} m");
                contentStream.AddCommand($"{xA.ToPdfStringF4()} {yA.ToPdfStringF4()} l");
                contentStream.AddCommand($"{xB.ToPdfStringF4()} {yB.ToPdfStringF4()} m");
                contentStream.AddCommand($"{ix2.ToPdfStringF4()} {iy2.ToPdfStringF4()} l");

                ux = odx / oLen;
                uy = ody / oLen;
                midX = (ox1 + ox2) / 2.0;
                midY = (oy1 + oy2) / 2.0;
                leftDist = 2.15;
                rightDist = 0.25;
                xA = midX - leftDist * ux;
                yA = midY - leftDist * uy;
                xB = midX + rightDist * ux;
                yB = midY + rightDist * uy;
                contentStream.AddCommand($"{ox1.ToPdfStringF4()} {oy1.ToPdfStringF4()} m");
                contentStream.AddCommand($"{xA.ToPdfStringF4()} {yA.ToPdfStringF4()} l");
                contentStream.AddCommand($"{xB.ToPdfStringF4()} {yB.ToPdfStringF4()} m");
                contentStream.AddCommand($"{ox2.ToPdfStringF4()} {oy2.ToPdfStringF4()} l");
            }
            else
            {
                contentStream.AddCommand($"{ix1.ToPdfStringF4()} {iy1.ToPdfStringF4()} m");
                contentStream.AddCommand($"{ix2.ToPdfStringF4()} {iy2.ToPdfStringF4()} l");
                if (!border.NeighborDouble)
                {
                    contentStream.AddCommand($"{ox1.ToPdfStringF4()} {oy1.ToPdfStringF4()} m");
                    contentStream.AddCommand($"{ox2.ToPdfStringF4()} {oy2.ToPdfStringF4()} l");
                }
            }
            contentStream.AddCommand("S");
        }

        private void DrawSlantDashDotBorder(PdfContentStream contentStream, PdfCellBorderData border, double x1, double y1, double x2, double y2)
        {
            contentStream.AddCommand(border.BorderColor.ToStrokeCommand());
            contentStream.AddCommand("Q");
            contentStream.AddCommand("q");
            contentStream.AddCommand($"{PdfCellBorderData.Small.ToPdfString()} w");
            contentStream.AddCommand(border.LineType == LineType.DiagonalUp || border.LineType == LineType.DiagonalDown ? "0 J" : "2 J");
            contentStream.AddCommand(PdfCellBorderData.DashDot);
            contentStream.AddCommand($"1 0 0.6 1 0 0 cm");
            var nx1 = x1 + y1 * 0.6d;
            var tx1 = nx1 - x1;
            var nx2 = x2 + y2 * 0.6d;
            var tx2 = nx2 - x2;
            contentStream.AddCommand($"{(x1 - tx1).ToPdfString()} {y1.ToPdfString()} m");
            contentStream.AddCommand($"{(x2 - tx2).ToPdfString()} {y2.ToPdfString()} l");
            contentStream.AddCommand("S");
            contentStream.AddCommand("Q");
            contentStream.AddCommand("q");
        }
    }
}
