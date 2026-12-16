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
            var OuterOffset = PdfCellBorderData.OuterOffset;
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
                oy1 = y1 + OuterOffset; oy2 = y2 + OuterOffset;
                ox1 = border.CutOuterAtStart ? x1 + G : (mStart ? x1 - OuterOffset : ox1);
                ox2 = border.CutOuterAtEnd ? x2 - G : (mEnd ? x2 + OuterOffset : ox2);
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
                oy1 = y1 - OuterOffset; oy2 = y2 - OuterOffset;
                ox1 = border.CutOuterAtStart ? x1 + G : (mStart ? x1 - OuterOffset : ox1);
                ox2 = border.CutOuterAtEnd ? x2 - G : (mEnd ? x2 + OuterOffset : ox2);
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
                ox1 = x1 - OuterOffset; ox2 = x2 - OuterOffset;
                oy2 = border.CutOuterAtEnd ? y2 - G : (mEnd ? y2 + OuterOffset : oy2);
                oy1 = border.CutOuterAtStart ? y1 + G : (mStart ? y1 - OuterOffset : oy1);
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
                ox1 = x1 + OuterOffset; ox2 = x2 + OuterOffset;
                oy2 = border.CutOuterAtEnd ? y2 - G : (mEnd ? y2 + OuterOffset : oy2);
                oy1 = border.CutOuterAtStart ? y1 + G : (mStart ? y1 - OuterOffset : oy1);
                if (border.NeighborDiagAtStart) oy1 = y1 + G + 0.5d;
                if (border.NeighborDiagAtEnd) oy2 = y2 - G - 0.5d;
            }
            else if (border.LineType == LineType.DiagonalUp || border.LineType == LineType.DiagonalDown)
            {
                // Angle-aware double diagonal. Two lines parallel to the cell diagonal, offset ±h
                // perpendicular to it so the gap equals the straight-border gap at ANY slope, each
                // clipped to the box's inner-border rectangle so it tucks into the corners (this is
                // what the old fixed 0.6/4.87/0.98/0.765 tucks were approximating for one angle).
                double ddx = x2 - x1, ddy = y2 - y1;
                double dlen = System.Math.Sqrt(ddx * ddx + ddy * ddy);
                double upx = ddx / dlen, upy = ddy / dlen;        // unit vector along the diagonal
                double npx = -upy, npy = upx;                     // unit perpendicular
                double h = (G + PdfCellBorderData.OuterOffset) / 2.0;  // half-gap == straight border's (0.6125)

                double rxMin = System.Math.Min(x1, x2) + G, rxMax = System.Math.Max(x1, x2) - G;
                double ryMin = System.Math.Min(y1, y2) + G, ryMax = System.Math.Max(y1, y2) - G;

                ClipSegToRect(x1 + h * npx, y1 + h * npy, x2 + h * npx, y2 + h * npy,
                              rxMin, ryMin, rxMax, ryMax, out ix1, out iy1, out ix2, out iy2);
                ClipSegToRect(x1 - h * npx, y1 - h * npy, x2 - h * npx, y2 - h * npy,
                              rxMin, ryMin, rxMax, ryMax, out ox1, out oy1, out ox2, out oy2);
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
            bool diagDoubleGap = (border.LineType == LineType.DiagonalUp || border.LineType == LineType.DiagonalDown) && 
                                    DiagonalUp.BorderStyle != ExcelBorderStyle.None &&
                                    DiagonalDown.BorderStyle != ExcelBorderStyle.None &&
                                    iLen > 1e-6 &&
                                    oLen > 1e-6;

            if (diagDoubleGap)
            {
                double hGap = (G + PdfCellBorderData.OuterOffset) / 2.0;
                double cx = (x1 + x2) / 2.0, cy = (y1 + y2) / 2.0;
                double ovx = x2 - x1, ovy = -(y2 - y1);                 // the other diagonal's direction

                double ux = idx / iLen, uy = idy / iLen;
                double sinT = 2.0 * System.Math.Abs(ux * uy);           // sin(angle between the two diagonals)
                if (sinT < 0.05) sinT = 0.05;
                double half = hGap / sinT;   // length to clear the other border

                LineIntersect(ix1, iy1, ux, uy, cx, cy, ovx, ovy, out double gx, out double gy);
                double xA = gx - half * ux, yA = gy - half * uy;
                double xB = gx + half * ux, yB = gy + half * uy;
                contentStream.AddCommand($"{ix1.ToPdfStringF4()} {iy1.ToPdfStringF4()} m");
                contentStream.AddCommand($"{xA.ToPdfStringF4()} {yA.ToPdfStringF4()} l");
                contentStream.AddCommand($"{xB.ToPdfStringF4()} {yB.ToPdfStringF4()} m");
                contentStream.AddCommand($"{ix2.ToPdfStringF4()} {iy2.ToPdfStringF4()} l");

                ux = odx / oLen; uy = ody / oLen;
                LineIntersect(ox1, oy1, ux, uy, cx, cy, ovx, ovy, out gx, out gy);
                xA = gx - half * ux; yA = gy - half * uy;
                xB = gx + half * ux; yB = gy + half * uy;
                contentStream.AddCommand($"{ox1.ToPdfStringF4()} {oy1.ToPdfStringF4()} m");
                contentStream.AddCommand($"{xA.ToPdfStringF4()} {yA.ToPdfStringF4()} l");
                contentStream.AddCommand($"{xB.ToPdfStringF4()} {yB.ToPdfStringF4()} m");
                contentStream.AddCommand($"{ox2.ToPdfStringF4()} {oy2.ToPdfStringF4()} l");
            }
            else
            {
                bool loserOnSharedEdge = border.NeighborDouble
                    && (border.LineType == LineType.Right || border.LineType == LineType.Bottom);
                if (!loserOnSharedEdge)
                {
                    contentStream.AddCommand($"{ix1.ToPdfStringF4()} {iy1.ToPdfStringF4()} m");
                    contentStream.AddCommand($"{ix2.ToPdfStringF4()} {iy2.ToPdfStringF4()} l");
                    contentStream.AddCommand($"{ox1.ToPdfStringF4()} {oy1.ToPdfStringF4()} m");
                    contentStream.AddCommand($"{ox2.ToPdfStringF4()} {oy2.ToPdfStringF4()} l");
                }
            }
            contentStream.AddCommand("S");
        }

        private static void LineIntersect(double px, double py, double ux, double uy, double qx, double qy, double vx, double vy, out double ix, out double iy)
        {
            double den = ux * vy - uy * vx;
            if (System.Math.Abs(den) < 1e-9) { ix = px; iy = py; return; }
            double t = ((qx - px) * vy - (qy - py) * vx) / den;
            ix = px + t * ux; iy = py + t * uy;
        }

        private static void ClipSegToRect(double ax, double ay, double bx, double by, double xmin, double ymin, double xmax, double ymax, out double cx1, out double cy1, out double cx2, out double cy2)
        {
            double dx = bx - ax, dy = by - ay;
            double t0 = 0.0, t1 = 1.0;
            double[] p = { -dx, dx, -dy, dy };
            double[] q = { ax - xmin, xmax - ax, ay - ymin, ymax - ay };
            for (int i = 0; i < 4; i++)
            {
                if (System.Math.Abs(p[i]) < 1e-9)
                {
                    if (q[i] < 0) { cx1 = ax; cy1 = ay; cx2 = ax; cy2 = ay; return; } // parallel & outside
                }
                else
                {
                    double r = q[i] / p[i];
                    if (p[i] < 0) { if (r > t1) { cx1 = ax; cy1 = ay; cx2 = ax; cy2 = ay; return; } if (r > t0) t0 = r; }
                    else { if (r < t0) { cx1 = ax; cy1 = ay; cx2 = ax; cy2 = ay; return; } if (r < t1) t1 = r; }
                }
            }
            cx1 = ax + t0 * dx; cy1 = ay + t0 * dy;
            cx2 = ax + t1 * dx; cy2 = ay + t1 * dy;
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
