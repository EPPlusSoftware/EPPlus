/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  22/10/2022         EPPlus Software AB           EPPlus v6
 *************************************************************************************************/
using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Graphics;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Statistical;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
namespace EPPlus.Export.ImageRenderer.Svg.Chart
{
    internal class ChartTrendlineRenderer : ChartDrawingObject
    {
        private ExcelChartTrendline _trendline;
        private double[] _ySerie;
        private List<double> _xSerieNumeric;
        private ExcelChart _chartType;
        private bool _useSecondaryAxis;
        private int _serieCount, _seriePos;
        public ChartTrendlineRenderer(ChartRenderer svgChart, ExcelChartTrendline trendline, List<object> xSerie, List<object> ySerie, ExcelChart chartType, int seriePos) : base(svgChart)
        {
            _chartType = chartType;
            _trendline = trendline;
            _xSerieNumeric = GetXSerie(xSerie);
            _ySerie = ySerie.Select(y => ConvertUtil.GetValueDouble(y)).ToArray();
            _useSecondaryAxis = chartType.UseSecondaryAxis;
            _serieCount = _chartType.Series.Count;
            _seriePos = seriePos;
            double m, b;
            switch (trendline.Type)
            {
                case eTrendLine.Linear:
                    CalculateLinear();
                    //Coordinates.Add(new Coordinate(0, GetLinearValueAtPosition(_xSerie[0])));
                    //Coordinates.Add(new Coordinate(_xSerie.Count-1, GetLinearValueAtPosition(xSerie.Count-1)));
                    m = Coefficients[0];
                    b = Coefficients[1];
                    Coordinates.Add(new Coordinate(0, m * _xSerieNumeric[0] + b));
                    Coordinates.Add(new Coordinate(_xSerieNumeric.Count-1, m * ConvertUtil.GetValueDouble(_xSerieNumeric[_xSerieNumeric.Count-1]) + b));
                    break;
                case eTrendLine.Exponential:
                    CalculateExponential();
                    m = Coefficients[0];
                    b = Coefficients[1];
                    CreateCoordinates(x => b * Math.Exp(m * x));
                    break;
                case eTrendLine.Logarithmic:
                    CalculateLogarithmic();
                    m = Coefficients[0];
                    b = Coefficients[1];
                    CreateCoordinates(x => m * Math.Log(x) + b);
                    break;
                case eTrendLine.Polynomial:
                    CalculatePolynomial();
                    CreateCoordinates(x => PredictPolynomial(x));
                    break;
                case eTrendLine.Power:
                    CalculatePower();

                    m = Coefficients[0];
                    b = Coefficients[1];
                    CreateCoordinates(x => Math.Exp(_powerLnB + m * Math.Log(x)));
                    //CreateCoordinates(x => b * Math.Pow(x, m));
                    break;
                case eTrendLine.MovingAverage:
                    CalculateMoveingAverage();

                    for (int i = ((int)_trendline.Period) - 1; i < _xSerieNumeric.Count; i++)
                    {
                        var x = i;
                        var y = GetMonthlyAverageAtPosition(i);

                        Coordinates.Add(new Coordinate(x, y));
                    }


                    break;
                default:
                    //Should not happen unless new trendline types arrive.
                    throw new NotImplementedException("Trendline type not implemented.");
            }
        }

        private void CreateDatalabel()
        {
            if (_trendline.DisplayEquation == false && _trendline.DisplayRSquaredValue == false)
            {
                return;
            }
            //Display the label for the trendline with equation and R² value.
            var lbl = _trendline.Label;
            var coord = RenderCoordinates;
            var x = ChartRenderer.Plotarea.Group.Left + coord[coord.Length - 2];
            var y = ChartRenderer.Plotarea.Group.Top + coord[coord.Length - 1];
            double width = 0, height = 0;

            if (_trendline.Label.Layout.HasLayout)
            {
                var mlRect = GetRectFromManualLayout(ChartRenderer, _trendline.Label.Layout);
                x += mlRect.Left;
                y += mlRect.Top;
                if (lbl.Layout.ManualLayout.Width.HasValue && lbl.Layout.ManualLayout.Height.HasValue)
                {
                    width = mlRect.Width;
                    height = mlRect.Height;
                }
            }

            if (width > 0 && height > 0)
            {
                DataLabel = new DrawingTextBox(ChartRenderer.RenderContext, Chart, ChartRenderer.ChartArea.Rectangle, DefaultFonts2007Style.DataLabels, x, y, width, height);
                DataLabel.TextBody.AutoSize = false;
            }
            else
            {
                DataLabel = new DrawingTextBox(ChartRenderer.RenderContext, Chart, ChartRenderer.Bounds, DefaultFonts2007Style.DataLabels, ChartRenderer.Bounds.Width, ChartRenderer.Bounds.Height);
                if (x > 0)
                {
                    DataLabel.Left = x;
                }
                if (y > 0)
                {
                    DataLabel.Top = y;
                }
                DataLabel.TextBody.AutoSize = true;
            }
            DataLabel.ImportTextBodyAndParagraphs(lbl.TextBody, true, OfficeOpenXml.Style.ExcelHorizontalAlignment.Center);
            var labelText = "";
            if (_trendline.DisplayEquation)
            {
                labelText += Formula;
            }
            if (_trendline.DisplayRSquaredValue)
            {
                if (labelText.Length > 0)
                {
                    labelText += Environment.NewLine;
                }
                labelText += RSquare;
            }
            AddLblText(DataLabel, labelText);
            DataLabel.LeftMargin = DataLabel.RightMargin = 4;
            DataLabel.TopMargin = DataLabel.BottomMargin = 2;

            //Set datalabel position.
            if (DataLabel.Left + 5 > ChartRenderer.Bounds.Right)
            {
                DataLabel.Left = ChartRenderer.Bounds.Right - DataLabel.Width - 5;
            }
            else
            {
                DataLabel.Left -= (DataLabel.Width + 5);
            }

            if (DataLabel.Left < 0)
            {
                DataLabel.Left = 0;
            }

            if (DataLabel.Top - DataLabel.Height / 2 > ChartRenderer.Bounds.Bottom)
            {
                DataLabel.Top = ChartRenderer.Bounds.Bottom - DataLabel.Height / 2;
            }
            else
            {
                DataLabel.Top -= DataLabel.Height / 2;
            }

            if (DataLabel.Top < 0)
            {
                DataLabel.Top = 0;
            }

            //Calculate alignment
            foreach(var paragraph in DataLabel.TextBody.Paragraphs)
            {
                paragraph.HorizontalAlignment = TextAlignment.Center;
            }
            DataLabel.TextBody.RecalculateParagraphs();


            DataLabel.Rectangle.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, _trendline.Label.Fill, Chart.StyleManager.Style?.TrendlineLabel.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, Color.Transparent);
            DataLabel.Rectangle.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _trendline.Label.Border, Chart.StyleManager.Style?.TrendlineLabel.BorderReference.Color, true, GetDefaultBorderColor, _trendline.Label.Border.Width);
            DataLabel.Rectangle.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, _trendline.Label.Effect);
        }

        private void AddLblText(DrawingTextBox lbl, string labelText)
        {
            int pIx = 0;
            var ix = labelText.IndexOf("|ss:");
            var p = lbl.TextBody.Paragraphs.FirstOrDefault();
            while (ix >= 0 && ix < labelText.Length)
            {
                if(p==null)
                {
                    lbl.AddText(labelText.Substring(pIx, ix - pIx));
                    }
                else
                {
                    p.AddText(labelText.Substring(pIx, ix - pIx));
                }
                var endIx = labelText.IndexOf("|", ix + 4);
                var rt = new RichTextFormatDrawing(lbl.TextBody.Paragraphs[0].DefaultParagraphFont) { SuperScript = true, Text = labelText.Substring(ix + 4, endIx - ix - 4) };
                lbl.TextBody.Paragraphs[0].AddRichText(rt);
                pIx = endIx + 1;
                ix = labelText.IndexOf("|ss:", pIx);
            }

            //Uncommenting this doubles the line in the case ix <0
            //Left as comment just in case there is some edge-cases
            //if (ix < 0)
            //{
            //    lbl.TextBody.Paragraphs[0].AddText(labelText);
            //}
            if (pIx < labelText.Length)
            {
                if (p == null)
                {
                    lbl.AddText(labelText.Substring(pIx, labelText.Length - pIx));
                }
                else
                {
                    p.AddText(labelText.Substring(pIx, labelText.Length - pIx));
                }
            }

            //Should probably be a callback
            lbl.TextBody.RecalculateParagraphs();
            lbl.TextBody.Top = lbl.TextBody.GetAlignmentVertical();
        }

        //private void CalculateLinear()
        //{
        //    var n = _xSerie.Count-ChartRenderer.TrendLineForward;
        //    //var sumX = (double)n * (n + 1) / 2;
        //    var sumY = _ySerie.Sum(y => y);
        //    //var sumX2 = (double)n * (n + 1) * (2 * n + 1) / 6;
        //    var sumXY = 0D;

        //    double slope, intercept;
        //    if (double.IsNaN(_trendline.Intercept))
        //    {
        //        var sumX = (double)n * (n + 1) / 2;
        //        var sumX2 = (double)n * (n + 1) * (2 * n + 1) / 6;
        //        for (int i = 0; i < _ySerie.Length; i++)
        //        {
        //            double x = _xSerie[i];
        //            sumXY += _ySerie[i] * (i + 1);
        //        }
        //        //Slope
        //        slope = (n * sumXY - sumX * sumY) / (n * sumX2 - sumX * sumX);
        //        //Intercept 
        //        intercept = (sumY - slope * sumX) / n;
        //    }
        //    else
        //    {
        //        var sumX = _xSerie.Sum(x => x);
        //        var sumX2 = _xSerie.Sum(x => x * x);
        //        intercept = _trendline.Intercept;
        //        for (int i = 0; i < _ySerie.Length; i++)
        //        {
        //            double x = _xSerie[i];
        //            sumXY += x * (_ySerie[i] - intercept);  // x = i+1
        //        }

        //        slope = sumXY / sumX2;
        //    }

        //    //var r2 = Math.Pow(Pearson.PearsonImpl(_ySerie.Cast<double>(), GetLinearSerie(slope, intercept)), 2);
        //    var r2 = CalculateRSquared(x => slope * x + intercept, _ySerie, _trendline.Intercept);
        //    Coefficients = [slope, intercept];
        //    Formula = $"y={slope:N4}x{(GetValueAndSignSuppressZero(intercept))}";
        //    RSquare = $"R²={r2:N4}";
        //}
        private void CalculateLinear()
        {
            // Fit only on points that have a y value. Forward x values are only for drawing.
            bool isCount = _xSerieNumeric.Count > 0 && _xSerieNumeric.First() is string;

            var n = _ySerie.Length;

            double slope, intercept;
            if (double.IsNaN(_trendline.Intercept))
            {
                // Centered least squares: stays exact with large x values such as date serials (~46 000)
                double meanX = 0, meanY = 0;
                for (int i = 0; i < n; i++)
                {
                    meanX += isCount ? i : _xSerieNumeric[i];
                    meanY += _ySerie[i];
                }
                meanX /= n;
                meanY /= n;

                double sxy = 0, sxx = 0;
                for (int i = 0; i < n; i++)
                {
                    var dx = (isCount ? i : _xSerieNumeric[i]) - meanX;
                    sxy += dx * (_ySerie[i] - meanY);
                    sxx += dx * dx;
                }
                slope = sxy / sxx;
                intercept = meanY - slope * meanX;
            }
            else
            {
                // Fixed intercept: minimise Σ(y - b - m·x)²  =>  m = Σx(y - b) / Σx²
                intercept = _trendline.Intercept;
                double sxy = 0, sxx = 0;
                for (int i = 0; i < n; i++)
                {
                    var x = isCount ? i : _xSerieNumeric[i];
                    sxy += x * (_ySerie[i] - intercept);
                    sxx += x * x;
                }
                slope = sxy / sxx;
            }

            var r2 = CalculateRSquared(x => slope * x + intercept, _ySerie, _trendline.Intercept);
            Coefficients = [slope, intercept];
            Formula = $"y={slope:N4}x{GetValueAndSignSuppressZero(intercept)}";
            RSquare = $"R²={r2:N4}";
        }
        private string GetValueAndSignSuppressZero(double value)
        {
            if (value > 0)
            {
                return $"+{value.ToString("G5")}";
            }
            else if (value < 0)
            {
                return $"-{value.ToString("G5")}";
            }
            return "";
        }

        private void CalculateExponential()
        {
            // y = b·e^(m·x)  =>  ln(y) = ln(b) + m·x, a linear fit on (x, ln y)
            var n = _ySerie.Length;
            var lnY = new double[n];
            for (int i = 0; i < n; i++) lnY[i] = Math.Log(_ySerie[i]);   // Excel requires y > 0

            double slope, lnIntercept;
            if (double.IsNaN(_trendline.Intercept))
            {
                double meanX = 0, meanLnY = 0;
                for (int i = 0; i < n; i++)
                {
                    meanX += _xSerieNumeric[i];
                    meanLnY += lnY[i];
                }
                meanX /= n;
                meanLnY /= n;

                double sxy = 0, sxx = 0;
                for (int i = 0; i < n; i++)
                {
                    var dx = _xSerieNumeric[i] - meanX;
                    sxy += dx * (lnY[i] - meanLnY);
                    sxx += dx * dx;
                }
                slope = sxy / sxx;
                lnIntercept = meanLnY - slope * meanX;
            }
            else
            {
                lnIntercept = Math.Log(_trendline.Intercept);
                double sxy = 0, sxx = 0;
                for (int i = 0; i < n; i++)
                {
                    var x = _xSerieNumeric[i];
                    sxy += x * (lnY[i] - lnIntercept);
                    sxx += x * x;
                }
                slope = sxy / sxx;
            }

            var intercept = Math.Exp(lnIntercept);

            var r2 = Math.Pow(Pearson.PearsonImpl(_ySerie.Cast<double>(), GetExponentialSerie(slope, intercept)), 2);
            Coefficients = [slope, intercept];
            Formula = $"y = {intercept:G5}e|ss:{slope:G3}x| ";
            RSquare = $"R² = {r2:N4} ";
        }
        //private void CalculateLogarithmic()
        //{
        //    var n = _xSerieNumeric.Count;
        //    var logSerie = _xSerieNumeric.Select(x => Math.Log(_xSerieNumeric.IndexOf(x) + 1)).ToList();
        //    var sumLnX = logSerie.Sum(x => x);
        //    var sumLnX2 = logSerie.Sum(x => x * x);
        //    var sumY = _ySerie.Sum(x => ConvertUtil.GetValueDouble(x));

        //    var sumLnXY = 0D;// _ySerie.Sum(x => ConvertUtil.GetValueDouble(x) * Math.Log(_ySerie.IndexOf(x) + 1));
        //    for (int i = 0; i < _ySerie.Length; i++)
        //    {
        //        sumLnXY += _ySerie[i] * logSerie[i];
        //    }

        //    //Slope
        //    var slope = (n * sumLnXY - sumLnX * sumY) / (n * sumLnX2 - sumLnX * sumLnX);
        //    //Intercept 
        //    var intercept = (sumY - slope * sumLnX) / n;

        //    Coefficients = [slope, intercept];

        //    var r2 = CalculateRSquared(x => slope * Math.Log(x) + intercept, _ySerie, _trendline.Intercept);
        //    Formula = $"y = {slope:G5}ln(x) + {intercept:G5}";
        //    RSquare = $"R² = {r2:N4}";
        //}
        private void CalculateLogarithmic()
        {
            // y = m·ln(x) + b, a linear fit on (ln x, y). Excel requires x > 0.
            var n = _ySerie.Length;
            var lnX = new double[n];
            for (int i = 0; i < n; i++) lnX[i] = Math.Log(_xSerieNumeric[i]);

            double meanLnX = 0, meanY = 0;
            for (int i = 0; i < n; i++)
            {
                meanLnX += lnX[i];
                meanY += _ySerie[i];
            }
            meanLnX /= n;
            meanY /= n;

            double sxy = 0, sxx = 0;
            for (int i = 0; i < n; i++)
            {
                var dx = lnX[i] - meanLnX;
                sxy += dx * (_ySerie[i] - meanY);
                sxx += dx * dx;
            }

            var slope = sxy / sxx;
            var intercept = meanY - slope * meanLnX;

            Coefficients = [slope, intercept];

            var r2 = CalculateRSquared(x => slope * Math.Log(x) + intercept, _ySerie, double.NaN);
            Formula = $"y = {slope:G5}ln(x){GetValueAndSignSuppressZero(intercept)}";
            RSquare = $"R² = {r2:N4}";
        }
        private double _polyMu, _polyScale = 1;
        private double[] _polyT;   // coefficients in t = (x - mu) / scale

        public void CalculatePolynomial()
        {
            var isForced = !double.IsNaN(_trendline.Intercept);
            int n = _ySerie.Length;
            int order = Math.Min((int)_trendline.Order, n - 1);
            int coeffCount = order + (isForced ? 0 : 1);

            // Step 0: center (unless forced) and scale x
            double mu = 0;
            if (!isForced)
            {
                for (int i = 0; i < n; i++) mu += _xSerieNumeric[i];
                mu /= n;
            }
            double s = 0;
            for (int i = 0; i < n; i++) s = Math.Max(s, Math.Abs(_xSerieNumeric[i] - mu));
            if (s == 0) s = 1;

            double c0 = isForced ? _trendline.Intercept : 0;

            // Step 1: build sums in t
            var sumT = new double[2 * order + 1];
            var sumTY = new double[order + 1];
            for (int i = 0; i < n; i++)
            {
                double t = (_xSerieNumeric[i] - mu) / s;
                double y = _ySerie[i] - c0;
                double tPow = 1.0;
                for (int k = 0; k <= 2 * order; k++)
                {
                    sumT[k] += tPow;
                    if (k <= order) sumTY[k] += tPow * y;
                    tPow *= t;
                }
            }

            // Step 2: augmented matrix (unchanged)
            var matrix = new double[coeffCount, coeffCount + 1];
            int offset = isForced ? 2 : 0;
            for (int row = 0; row < coeffCount; row++)
            {
                for (int col = 0; col < coeffCount; col++)
                    matrix[row, col] = sumT[row + col + offset];
                matrix[row, coeffCount] = sumTY[row + offset / 2];
            }

            // Step 3: Gauss-Jordan with partial pivoting
            for (int i = 0; i < coeffCount; i++)
            {
                int maxRow = i;
                for (int k = i + 1; k < coeffCount; k++)
                    if (Math.Abs(matrix[k, i]) > Math.Abs(matrix[maxRow, i])) maxRow = k;

                for (int k = 0; k <= coeffCount; k++)
                    (matrix[i, k], matrix[maxRow, k]) = (matrix[maxRow, k], matrix[i, k]);

                double pivot = matrix[i, i];
                if (Math.Abs(pivot) < 1e-12)
                    throw new InvalidOperationException("Polynomial trendline: singular system (too few distinct x values for the order).");

                for (int k = 0; k <= coeffCount; k++) matrix[i, k] /= pivot;

                for (int j = 0; j < coeffCount; j++)
                {
                    if (j == i) continue;
                    double factor = matrix[j, i];
                    for (int k = 0; k <= coeffCount; k++) matrix[j, k] -= factor * matrix[i, k];
                }
            }

            // Step 4: coefficients in t
            _polyMu = mu;
            _polyScale = s;
            _polyT = new double[order + 1];
            if (isForced)
            {
                _polyT[0] = c0;
                for (int i = 0; i < coeffCount; i++) _polyT[i + 1] = matrix[i, coeffCount];
            }
            else
            {
                for (int i = 0; i < coeffCount; i++) _polyT[i] = matrix[i, coeffCount];
            }

            // Step 5: convert to raw x for display: Σ c_k·((x-μ)/s)^k  =>  Σ a_j·x^j
            Coefficients = new double[order + 1];
            for (int k = 0; k <= order; k++)
            {
                double ck = _polyT[k] / Math.Pow(s, k);
                double binom = 1;                       // C(k, j)
                for (int j = k; j >= 0; j--)
                {
                    Coefficients[j] += ck * binom * Math.Pow(-mu, k - j);
                    binom = binom * j / (k - j + 1);    // C(k, j-1)
                }
            }

            Formula = "y = " + GetPolynormFormula();
            var r2 = CalculateRSquared(PredictPolynomial, _ySerie, _trendline.Intercept);
            RSquare = $"R² = {r2:N4}";
        }

        private double PredictPolynomial(double x)
        {
            double t = (x - _polyMu) / _polyScale;
            double y = 0;
            for (int k = _polyT.Length - 1; k >= 0; k--) y = y * t + _polyT[k];   // Horner
            return y;
        }
        //public void CalculatePolynomial()
        //{

        //    /*
        //      Σy    = c·n   + b·Σx  + a·Σx²
        //      Σxy   = c·Σx  + b·Σx² + a·Σx³
        //      Σx²y  = c·Σx² + b·Σx³ + a·Σx⁴
        //      Σx³y  = c·Σx³ + b·Σx⁴ + a·Σx⁵
        //      ...
        //    */

        //    var isForced = double.IsNaN(_trendline.Intercept) == false;
        //    int n = _ySerie.Length;
        //    var order = Math.Min((int)_trendline.Order, n - 1);
        //    int coeffCount = order + (isForced ? 0 : 1);

        //    // Step 1: Build sums
        //    double[] sumX = new double[2 * order + 1];
        //    double[] sumXY = new double[order + 1];

        //    if (isForced)
        //    {
        //        //Todo:Add intercept to the formula and adjust the y values accordingly
        //        var intercept = _trendline.Intercept;
        //        double[] yAdj = new double[n];
        //        for (int i = 0; i < n; i++)
        //        {
        //            yAdj[i] = _ySerie[i] - intercept;
        //        }

        //        for (int i = 0; i < n; i++)
        //        {
        //            double xPow = 1.0;
        //            for (int k = 0; k <= 2 * order; k++)
        //            {
        //                sumX[k] += xPow;
        //                if (k <= order)
        //                    sumXY[k] += xPow * yAdj[i];
        //                xPow *= i + 1;
        //            }
        //        }
        //    }
        //    else
        //    {
        //        for (int i = 0; i < n; i++)
        //        {
        //            double xPow = 1.0;
        //            for (int k = 0; k <= 2 * order; k++)
        //            {
        //                sumX[k] += xPow;
        //                if (k <= order)
        //                    sumXY[k] += xPow * _ySerie[i];
        //                xPow *= i + 1;
        //            }
        //        }
        //    }

        //    // Step 2: Build augmented matrix
        //    double[,] matrix = new double[coeffCount, coeffCount + 1];

        //    int offset = isForced ? 2 : 0;
        //    for (int row = 0; row < coeffCount; row++)
        //    {
        //        for (int col = 0; col < coeffCount; col++)
        //            matrix[row, col] = sumX[row + col + offset];
        //        matrix[row, coeffCount] = sumXY[row + (offset / 2)];
        //    }

        //    // Step 3: Gaussian elimination with partial pivoting
        //    for (int i = 0; i < coeffCount; i++)
        //    {
        //        // Find best pivot
        //        int maxRow = i;
        //        for (int k = i + 1; k < coeffCount; k++)
        //        {
        //            if (Math.Abs(matrix[k, i]) > Math.Abs(matrix[maxRow, i]))
        //                maxRow = k;
        //        }

        //        // Swap rows
        //        for (int k = 0; k <= coeffCount; k++)
        //        {
        //            double temp = matrix[i, k];
        //            matrix[i, k] = matrix[maxRow, k];
        //            matrix[maxRow, k] = temp;
        //        }

        //        // Divide pivot row
        //        double pivot = matrix[i, i];
        //        for (int k = 0; k <= coeffCount; k++)
        //            matrix[i, k] /= pivot;

        //        // Eliminate column from other rows
        //        for (int j = 0; j < coeffCount; j++)
        //        {
        //            if (j != i)
        //            {
        //                double factor = matrix[j, i];
        //                for (int k = 0; k <= coeffCount; k++)
        //                    matrix[j, k] -= factor * matrix[i, k];
        //            }
        //        }
        //    }

        //    // Step 4: Extract coefficients
        //    Coefficients = new double[order + 1];
        //    if (isForced)
        //    {
        //        Coefficients[0] = _trendline.Intercept;
        //        for (int i = 0; i < coeffCount; i++)
        //        {
        //            Coefficients[i + 1] = matrix[i, coeffCount];
        //        }
        //    }
        //    else
        //    {
        //        for (int i = 0; i < coeffCount; i++)
        //        {
        //            Coefficients[i] = matrix[i, coeffCount];
        //        }
        //    }
        //    Formula = "y = " + GetPolynormFormula();
        //    var r2 = CalculateRSquared(x => PredictLinear(x), _ySerie, _trendline.Intercept);
        //    RSquare = $"R² = {r2:N4}";
        //}

        private double _powerLnB;

        private void CalculatePower()
        {
            // y = b·x^m  =>  ln y = ln b + m·ln x. Excel requires x > 0 and y > 0.
            var n = _ySerie.Length;
            var lnX = new double[n];
            var lnY = new double[n];
            double meanLnX = 0, meanLnY = 0;
            for (int i = 0; i < n; i++)
            {
                lnX[i] = Math.Log(_xSerieNumeric[i]);
                lnY[i] = Math.Log(_ySerie[i]);
                meanLnX += lnX[i];
                meanLnY += lnY[i];
            }
            meanLnX /= n;
            meanLnY /= n;

            double sxy = 0, sxx = 0, syy = 0;
            for (int i = 0; i < n; i++)
            {
                var dx = lnX[i] - meanLnX;
                var dy = lnY[i] - meanLnY;
                sxy += dx * dy;
                sxx += dx * dx;
                syy += dy * dy;
            }

            var slope = sxy / sxx;
            _powerLnB = meanLnY - slope * meanLnX;
            var intercept = Math.Exp(_powerLnB);
            Coefficients = [slope, intercept];

            // R² of the linearized fit (ln x, ln y)
            var r2 = syy == 0 ? 1 : (sxy * sxy) / (sxx * syy);

            Formula = $"y = {intercept:G5}x|ss:{slope:G5}|";
            RSquare = $"R² = {r2:N4}";
        }

        private void CalculateMoveingAverage()
        {
            int n = _ySerie.Length;
            double[] result = new double[n];
            var period = (int)(double.IsNaN(_trendline.Period) || _trendline.Period < 2 ? 2 : _trendline.Period);
            for (int i = period - 1; i < n; i++)
            {
                double sum = 0;
                for (int j = 0; j < period; j++)
                    sum += _ySerie[i - j];
                result[i] = sum / period;
            }

            Coefficients = result;

            Formula = "";
            RSquare = "";
        }

        private string GetPolynormFormula()
        {
            var sb = new StringBuilder(Coefficients[0].ToString("G5"));
            for (var i = 1; i < Coefficients.Length; i++)
            {
                if (Coefficients[i - 1] >= 0)
                {
                    sb.Insert(0, " + ");
                }
                else
                {
                    sb.Insert(0, " - ");
                }

                if (i < 2)
                {
                    sb.Insert(0, $"{Math.Abs(Coefficients[i]):G5}x ");
                }
                else
                {
                    sb.Insert(0, $"{Math.Abs(Coefficients[i]):G5}x|ss:{i}| ");
                }
            }
            if (Coefficients[Coefficients.Length - 1] < 0)
            {
                sb.Insert(0, " - ");
            }

            return sb.ToString();
        }

        // Predict a y value for a given x
        public double PredictLinear(double x)
        {
            double y = 0;
            double xPow = 1.0;
            for (int i = 0; i < Coefficients.Length; i++)
            {
                y += Coefficients[i] * xPow;
                xPow *= x;
            }
            return y;
        }
        // Predict a y value for a given x
        //public double PredictPolynomial(double x)
        //{
        //    double y = 0;
        //    double xPow = 1.0;
        //    for (int i = 0; i < Coefficients.Length; i++)
        //    {
        //        y += Coefficients[i] * xPow;
        //        xPow *= x;
        //    }
        //    return y;
        //}
        private IEnumerable<double> GetExponentialSerie(double m, double b)
        {
            var l = new List<double>() { b };
            for (var i = 1; i < _xSerieNumeric.Count; i++)
            {
                l.Add(b * Math.Pow(Math.E, m * i));
            }
            return l;
        }
        public double CalculateRSquared(Func<double, double> predictFunc, double[] serieY, double forcedIntercept)
        {
            int n = serieY.Length;
            if (!double.IsNaN(forcedIntercept))
            {
                // Forced intercept: use squared Pearson correlation
                double meanY = serieY.Average();
                double[] predicted = new double[n];
                for (int i = 0; i < n; i++)
                    predicted[i] = predictFunc(i + 1);
                double meanP = predicted.Average();

                double sumYP = 0, sumY2 = 0, sumP2 = 0;
                for (int i = 0; i < n; i++)
                {
                    double dy = serieY[i] - meanY;
                    double dp = predicted[i] - meanP;
                    sumYP += dy * dp;
                    sumY2 += dy * dy;
                    sumP2 += dp * dp;
                }

                double r = sumYP / Math.Sqrt(sumY2 * sumP2);
                return r * r;
            }
            else
            {
                // Standard R²
                double meanY = serieY.Average();
                double ssRes = 0, ssTot = 0;
                for (int i = 0; i < n; i++)
                {
                    double residual = serieY[i] - predictFunc(i + 1);
                    double deviation = serieY[i] - meanY;
                    ssRes += residual * residual;
                    ssTot += deviation * deviation;
                }
                return 1.0 - (ssRes / ssTot);
            }
        }
        public double CalculateRSquaredPearson(Func<double, double> predictFunc, double[] serieY)
        {
            int n = serieY.Length;
            double meanA = serieY.Average();

            double[] predicted = new double[n];
            for (int i = 0; i < n; i++)
                predicted[i] = predictFunc(i + 1);
            double meanP = predicted.Average();

            double sumAP = 0, sumA2 = 0, sumP2 = 0;
            for (int i = 0; i < n; i++)
            {
                double da = serieY[i] - meanA;
                double dp = predicted[i] - meanP;
                sumAP += da * dp;
                sumA2 += da * da;
                sumP2 += dp * dp;
            }

            double r = sumAP / Math.Sqrt(sumA2 * sumP2);
            return r * r;
        }
        public double[] Coefficients { get; set; }
        public string Formula { get; set; }
        public string RSquare { get; set; }
        public DrawingTextBox DataLabel { get; set; }
        public override string ToString()
        {
            return _trendline.Type + "," + Formula + "," + RSquare;
        }
        internal void CreateRenderCoordinatesAndDatalabel()
        {
            CreateRenderCoordinates();
            CreateDatalabel();
        }
        public override void AppendRenderItems(List<Transform> renderItems)
        {
            var pathItem = new PathRenderItem(ChartRenderer.Plotarea.Rectangle);
            pathItem.Commands.Add(new EPPlusImageRenderer.PathCommand(PathCommandType.Move, RenderCoordinates));
            pathItem.Style.FillColor = "none";
            pathItem.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _trendline.Border, Chart.StyleManager.Style?.Trendline.BorderReference.Color, true, GetDefaultBorderColor, 0.75);
            pathItem.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, _trendline.Effect);
            renderItems.Add(pathItem);
        }

        private void CreateCoordinates(Func<double, double> predictPoint)
        {
            var x1 = -ChartRenderer.TrendLineBackward;
            var x2 = (_xSerieNumeric.Count - 1) + ChartRenderer.TrendLineForward % 1D;

            //We aim for 1 line per point for the trendline.
            var diff = (x2 - x1);
            var inc = diff / GetXInc(ChartRenderer.Bounds.Width);
            double y;
            for (double d = x1; d < x2; d += inc)
            {
                var x = (x2) * (d - x1) / diff;
                y = predictPoint(x + 1);
                Coordinates.Add(new Coordinate(x, y));
            }

            y = predictPoint(x2 + 1);
            Coordinates.Add(new Coordinate(x2, y));
        }
        private void CreateRenderCoordinates()
        {
            var isBar = _chartType.IsTypeBar();
            var isLine = _chartType.IsTypeLine();
            ChartAxisRenderer catAxis, valAxis;
            if (isBar)
            {
                valAxis = _useSecondaryAxis ? ChartRenderer.SecondHorizontalAxis : ChartRenderer.HorizontalAxis;
                catAxis = _useSecondaryAxis ? ChartRenderer.SecondVerticalAxis : ChartRenderer.VerticalAxis;
            }
            else
            {
                catAxis = _useSecondaryAxis ? ChartRenderer.SecondHorizontalAxis : ChartRenderer.HorizontalAxis;
                valAxis = _useSecondaryAxis ? ChartRenderer.SecondVerticalAxis : ChartRenderer.VerticalAxis;
            }

            var pa = ChartRenderer.Plotarea;
            var coordinates = new List<double>();
            for (var i = 0; i < Coordinates.Count; i++)
            {
                if (isLine)
                {
                    var x = catAxis.Min + Coordinates[i].X;
                    coordinates.Add(catAxis.GetPositionInPlotarea(x));
                    coordinates.Add(valAxis.GetPositionInPlotarea(Coordinates[i].Y));
                }
                else
                {
                    var count = (_xSerieNumeric.Count > _ySerie.Length ? _xSerieNumeric.Count : _ySerie.Length);
                    var ct = (ExcelBarChart)_chartType;
                    var yWidth = (isBar ? ChartRenderer.Plotarea.Rectangle.Height : ChartRenderer.Plotarea.Rectangle.Width);
                    var slotSize = valAxis.Values.Count;
                    var gapPercent = ct.GapWidth / 100D;     // Gap width between bars/columns in percent
                    var overlapPercent = ct.Overlap / 100D;  // Overlap  between bars/columns in percent            
                    var slotWidth = yWidth / slotSize;
                    var clusterWidth = slotWidth * 100 / (100 + ct.GapWidth);
                    var step = 1 - overlapPercent;
                    var barWidth = slotWidth / (1 + (count - 1) * step + gapPercent);
                    var halfGap = (barWidth * gapPercent) / 2;
                    if (isBar)
                    {

                        coordinates.Add(valAxis.GetPositionInPlotarea(Coordinates[i].Y));
                        coordinates.Add(catAxis.GetPositionInPlotarea(Coordinates[Coordinates.Count - 1].X - Coordinates[i].X));
                    }
                    else
                    {
                        coordinates.Add(catAxis.GetPositionInPlotarea(Coordinates[i].X+1));
                        coordinates.Add(valAxis.GetPositionInPlotarea(Coordinates[i].Y));
                    }
                }
            }
            RenderCoordinates = coordinates.ToArray();
        }

        //Get the incremental x value for the trendline points based on the distance between the start and end point of the trendline. The goal is to have approximately 3 point per data point in the trendline.
        private double GetXInc(double n)
        {
            int k = (int)Math.Round(Math.Log(n) / Math.Log(3) - 1);
            k = Math.Max(k, 0);
            return n / Math.Pow(2, k);
        }
        internal List<Coordinate> Coordinates { get; set; } = new List<Coordinate>();
        internal double[] RenderCoordinates { get; set; }
        List<double> _ma = null;
        private double GetMonthlyAverageAtPosition(double x)
        {
            if (_ma == null)
            {
                CalcMa((int)_trendline.Period);
            }

            int ix = (int)(x - _trendline.Period + 1);
            return _ma[ix];
        }

        private void CalcMa(int period)
        {
            _ma = new List<double>();
            double sum = 0;
            for (int i = 0; i < _ySerie.Length; i++)
            {
                sum += _ySerie[i];
                if (i >= period - 1)
                {

                    _ma.Add(sum / period);
                    sum -= _ySerie[i - period + 1];
                }
            }
        }   

        private double GetLinearValueAtPosition(double x)
        {
            return Coefficients[1] + Coefficients[0] * x;
        }
        internal override Color? DefaultFillColor => GetDefaultFillColorForElement(ChartRenderer.Theme, ChartElement.OtherLines, (int)Chart.Style);
        internal override Color? GetDefaultBorderColor()
        {
            return DefaultBorderColor;
        }
        internal override Color? GetDefaultFillColor()
        {
            return DefaultFillColor;
        }

        internal override Color? DefaultBorderColor
        {
            get
            {
                return GetTrendlineColor(ChartRenderer, _trendline.Border.Fill != null && _trendline.Border.Fill.IsEmpty);
            }
        }

        internal static Color? GetTrendlineColor(ChartRenderer chartRenderer, bool hasBorder)
        {
            var themedLine = GetThemedLine(chartRenderer.Theme, ChartElement.OtherLines, (int)chartRenderer.Chart.Style, hasBorder, out Color? lineColor);
            ////Kept here in case needed in future for effect etc.
            //var themedLine = GetThemedLine(ChartElement.ChartArea, (int)Chart.Style, out Color? lineCol);
            return lineColor;
        }
    }
}