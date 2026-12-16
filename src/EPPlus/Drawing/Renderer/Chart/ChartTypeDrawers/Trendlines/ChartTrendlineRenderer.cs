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
using OfficeOpenXml.Drawing.Renderer.RenderItems.Textbox;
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
        private double[] _fitX;          //x of the points used in the fit (blank, text and errors removed).
        private int _maPeriod;
        public ChartTrendlineRenderer(ChartRenderer svgChart, ExcelChartTrendline trendline, List<object> xSerie, List<object> ySerie, ExcelChart chartType, int seriePos) : base(svgChart)
        {
            _chartType = chartType;
            _trendline = trendline;

            var count = xSerie?.Count ?? ySerie.Count;
            _xSerieNumeric = UseCategoryNumberAsX(chartType)
                ? Enumerable.Range(1, count).Select(i => (double)i).ToList()
                : GetXSerie(xSerie);

            _useSecondaryAxis = chartType.UseSecondaryAxis;
            _serieCount = _chartType.Series.Count;
            _seriePos = seriePos;

            //Excel skips blank, text and error values when fitting a trendline.
            var fitX = new List<double>();
            var fitY = new List<double>();
            for (int i = 0; i < ySerie.Count && i < _xSerieNumeric.Count; i++)
            {
                if (ConvertUtil.IsExcelNumeric(ySerie[i]) == false) continue;
                fitX.Add(_xSerieNumeric[i]);
                fitY.Add(ConvertUtil.GetValueDouble(ySerie[i]));
            }
            _fitX = fitX.ToArray();
            _ySerie = fitY.ToArray();


            double m, b;
            if (IsValidForType() == false)
            {
                //Excel doesn't draw a trendline it can't calculate (too few points, or values <= 0 for log/exp/power).
                Formula = "";
                RSquare = "";
                return;
            }

            switch (trendline.Type)
            {
                case eTrendLine.Linear:
                    CalculateLinear();
                    m = Coefficients[0];
                    b = Coefficients[1];
                    CreateCoordinates(x => m * x + b, 1);   //A straight line only needs its end points.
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
                    if (CalculatePolynomial()) CreateCoordinates(PredictPolynomial);
                    break;
                case eTrendLine.Power:
                    CalculatePower();
                    m = Coefficients[0];
                    CreateCoordinates(x => Math.Exp(_powerLnB + m * Math.Log(x)));
                    break;
                case eTrendLine.MovingAverage:
                    CalculateMoveingAverage();
                    for (int i = _maPeriod - 1; i < _ySerie.Length; i++)
                    {
                        Coordinates.Add(new Coordinate(_fitX[i], Coefficients[i]));
                    }
                    break;
                default:
                    //Should not happen unless new trendline types arrive.
                    throw new NotImplementedException("Trendline type not implemented.");
            }
        }
        private void CreateCoordinates(Func<double, double> predict, int segments = 0)
        {
            var backward = double.IsNaN(_trendline.Backward) ? 0D : _trendline.Backward;
            var forward = double.IsNaN(_trendline.Forward) ? 0D : _trendline.Forward;
            var x1 = _fitX.Min() - backward;
            var x2 = _fitX.Max() + forward;
            if (segments <= 0) segments = Math.Max(2, (int)GetXInc(ChartRenderer.Bounds.Width));

            var inc = (x2 - x1) / segments;
            for (int i = 0; i <= segments; i++)
            {
                var x = i == segments ? x2 : x1 + i * inc;
                var y = predict(x);
                if (double.IsNaN(y) || double.IsInfinity(y)) continue;   //e.g. log/power with a backward past x = 0.
                Coordinates.Add(new Coordinate(x, y));
            }
        }

        private bool IsValidForType()
        {
            var n = _ySerie.Length;
            switch (_trendline.Type)
            {
                case eTrendLine.Exponential: return n >= 2 && _ySerie.All(y => y > 0);
                case eTrendLine.Logarithmic: return n >= 2 && _fitX.All(x => x > 0);
                case eTrendLine.Power: return n >= 2 && _fitX.All(x => x > 0) && _ySerie.All(y => y > 0);
                case eTrendLine.MovingAverage: return n >= 2;
                default: return n >= 2;
            }
        }
        /// <summary>
        /// Excel fits a trendline in a chart with a category axis on the category number 1..n, not on the category values.
        /// Scatter and bubble charts, and charts on a date axis, use the actual x values.
        /// </summary>
        private static bool UseCategoryNumberAsX(ExcelChart chartType)
        {
            if (chartType.IsTypeScatter() || chartType.IsTypeBubble()) return false;
            if (chartType.XAxis is ExcelChartAxisStandard catAx)
            {
                if (catAx.AxisType == eAxisType.Date) return false;
                //Same check as ChartAxisRenderer (l.81/92): a catAx with date values is a date axis.
                catAx.GetAxisValues(out bool isCount, out _, out bool isDate, out _);
                return (isDate && isCount == false) == false;
            }
            return true;
        }
        private void CreateDatalabel()
        {
            if (RenderCoordinates == null || 
                RenderCoordinates.Length < 4 || 
                (_trendline.DisplayEquation == false && _trendline.DisplayRSquaredValue == false)) return;
            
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
                DataLabel = new DrawingTextContainer(ChartRenderer.RenderContext, Chart, ChartRenderer.ChartArea.Rectangle, DefaultFonts2007Style.DataLabels, x, y, double.NaN, double.NaN);
                DataLabel.Name = "Textbox_Group";
                DataLabel.HasBackground = true;
                DataLabel.TextBody.AutoSize = false;
            }
            else
            {
                DataLabel = new DrawingTextContainer(ChartRenderer.RenderContext, Chart, ChartRenderer.Bounds, DefaultFonts2007Style.DataLabels, ChartRenderer.Bounds.Width, ChartRenderer.Bounds.Height);
                DataLabel.Name = "Textbox_Group";
                DataLabel.HasBackground = true;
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
                DataLabel.Left = ChartRenderer.Bounds.Right - DataLabel.BoxWidth - 5;
            }
            else
            {
                DataLabel.Left -= (DataLabel.BoxWidth + 5);
            }

            if (DataLabel.Left < 0)
            {
                DataLabel.Left = 0;
            }

            //Excel places the label with its top edge at the end point of the trendline (the label hangs below the end point).
            if (DataLabel.Top + DataLabel.BoxHeight > ChartRenderer.Bounds.Bottom)
            {
                DataLabel.Top = ChartRenderer.Bounds.Bottom - DataLabel.BoxHeight;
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

        private void AddLblText(DrawingTextContainer lbl, string labelText)
        {
            int pIx = 0;
            var ix = labelText.IndexOf("|ss:");
            var p = lbl.TextBody.Paragraphs.FirstOrDefault();
            while (ix >= 0 && ix < labelText.Length)
            {
                if(p==null)
                {
                    lbl.TextBody.AddParagraph(labelText.Substring(pIx, ix - pIx));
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
                    lbl.TextBody.AddParagraph(labelText.Substring(pIx, labelText.Length - pIx));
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

        private void CalculateLinear()
        {
            var n = _ySerie.Length;

            double slope, intercept;
            if (double.IsNaN(_trendline.Intercept))
            {
                // Centered least squares: stays exact with large x values such as date serials (~46 000)
                double meanX = 0, meanY = 0;
                for (int i = 0; i < n; i++)
                {
                    meanX += _fitX[i];
                    meanY += _ySerie[i];
                }
                meanX /= n;
                meanY /= n;

                double sxy = 0, sxx = 0;
                for (int i = 0; i < n; i++)
                {
                    var dx = _fitX[i] - meanX;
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
                    var x = _fitX[i];
                    sxy += x * (_ySerie[i] - intercept);
                    sxx += x * x;
                }
                slope = sxy / sxx;
            }
            
            var r2 = CalculateRSquared(x => slope * x + intercept, _ySerie, _trendline.Intercept);
            Coefficients = [slope, intercept];
            Formula = $"y = {FormatCoefficient(slope)}x{GetValueAndSignSuppressZero(intercept)}";
            RSquare = $"R² = {FormatGeneral(r2)}";
        }
        /// <summary>
        /// The x coefficient as Excel shows it: 1 is omitted and -1 is written as a minus sign.
        /// </summary>
        private static string FormatCoefficient(double value)
        {
            var s = FormatGeneral(value);
            if (s == "1") return "";
            if (s == "-1") return "-";
            return s;
        }

        private static string GetValueAndSignSuppressZero(double value)
        {
            var s = FormatGeneral(Math.Abs(value));
            if (s == "0") return "";
            return (value < 0 ? " - " : " + ") + s;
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
                    meanX += _fitX[i];
                    meanLnY += lnY[i];
                }
                meanX /= n;
                meanLnY /= n;

                double sxy = 0, sxx = 0;
                for (int i = 0; i < n; i++)
                {
                    var dx = _fitX[i] - meanX;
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
                    var x = _fitX[i];
                    sxy += x * (lnY[i] - lnIntercept);
                    sxx += x * x;
                }
                slope = sxy / sxx;
            }

            var intercept = Math.Exp(lnIntercept);

            var r2 = CalculateRSquaredPearson(x => intercept * Math.Exp(slope * x), _ySerie);
            Coefficients = [slope, intercept];
            Formula = $"y = {FormatCoefficient(intercept)}e|ss:{FormatGeneral(slope)}x|";
            RSquare = $"R² = {FormatGeneral(r2)}";
        }
        private void CalculateLogarithmic()
        {
            // y = m·ln(x) + b, a linear fit on (ln x, y). Excel requires x > 0.
            var n = _ySerie.Length;
            var lnX = new double[n];
            for (int i = 0; i < n; i++) lnX[i] = Math.Log(_fitX[i]);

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
            Formula = $"y = {FormatCoefficient(slope)}ln(x){GetValueAndSignSuppressZero(intercept)}";
            RSquare = $"R² = {FormatGeneral(r2)}";
        }
        private double _polyMu, _polyScale = 1;
        private double[] _polyT;   // coefficients in t = (x - mu) / scale

        public bool CalculatePolynomial()
        {
            var isForced = !double.IsNaN(_trendline.Intercept);
            int n = _ySerie.Length;
            int order = Math.Min((int)_trendline.Order, n - 1);
            int coeffCount = order + (isForced ? 0 : 1);

            // Step 0: center (unless forced) and scale x
            double mu = 0;
            if (!isForced)
            {
                for (int i = 0; i < n; i++) mu += _fitX[i];
                mu /= n;
            }
            double s = 0;
            for (int i = 0; i < n; i++) s = Math.Max(s, Math.Abs(_fitX[i] - mu));
            if (s == 0) s = 1;

            double c0 = isForced ? _trendline.Intercept : 0;

            // Step 1: build sums in t
            var sumT = new double[2 * order + 1];
            var sumTY = new double[order + 1];
            for (int i = 0; i < n; i++)
            {
                double t = (_fitX[i] - mu) / s;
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
                {
                    //Too few distinct x values for the order: Excel draws no trendline.
                    Formula = "";
                    RSquare = "";
                    return false;
                }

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
            RSquare = $"R² = {FormatGeneral(r2)}";

            return true;
        }

        private double PredictPolynomial(double x)
        {
            double t = (x - _polyMu) / _polyScale;
            double y = 0;
            for (int k = _polyT.Length - 1; k >= 0; k--) y = y * t + _polyT[k];   // Horner
            return y;
        }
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
                lnX[i] = Math.Log(_fitX[i]);
                lnY[i] = Math.Log(_ySerie[i]);
                meanLnX += lnX[i];
                meanLnY += lnY[i];
            }
            meanLnX /= n;
            meanLnY /= n;

            double sxy = 0, sxx = 0;
            for (int i = 0; i < n; i++)
            {
                var dx = lnX[i] - meanLnX;
                var dy = lnY[i] - meanLnY;
                sxy += dx * dy;
                sxx += dx * dx;
            }

            var slope = sxy / sxx;
            _powerLnB = meanLnY - slope * meanLnX;
            var intercept = Math.Exp(_powerLnB);
            Coefficients = [slope, intercept];

            // R² of the linearized fit (ln x, ln y)
            var r2 = CalculateRSquaredPearson(x => intercept * Math.Pow(x, slope), _ySerie);

            Formula = $"y = {FormatCoefficient(intercept)}x|ss:{FormatGeneral(slope)}|";
            RSquare = $"R² = {FormatGeneral(r2)}";
        }

        private void CalculateMoveingAverage()
        {
            int n = _ySerie.Length;
            _maPeriod = double.IsNaN(_trendline.Period) || _trendline.Period < 2 ? 2 : (int)_trendline.Period;
            var result = new double[n];
            double sum = 0;
            for (int i = 0; i < n; i++)
            {
                sum += _ySerie[i];
                if (i >= _maPeriod) sum -= _ySerie[i - _maPeriod];
                if (i >= _maPeriod - 1) result[i] = sum / _maPeriod;
            }
            Coefficients = result;
            Formula = "";
            RSquare = "";
        }

        private string GetPolynormFormula()
        {
            var sb = new StringBuilder();
            for (var k = Coefficients.Length - 1; k >= 0; k--)
            {
                var c = Coefficients[k];
                var abs = FormatGeneral(Math.Abs(c));
                if (abs == "0") continue;
                if (sb.Length == 0)
                {
                    if (c < 0) sb.Append('-');
                }
                else
                {
                    sb.Append(c < 0 ? " - " : " + ");
                }

                if (k == 0)
                {
                    sb.Append(abs);
                }
                else
                {
                    if (abs != "1") sb.Append(abs);
                    sb.Append(k == 1 ? "x" : $"x|ss:{k}|");
                }
            }
            return sb.Length == 0 ? "0" : sb.ToString();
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
                    predicted[i] = predictFunc(_fitX[i]);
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
                    double residual = serieY[i] - predictFunc(_fitX[i]);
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
                predicted[i] = predictFunc(_fitX[i]);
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
        public DrawingTextContainer DataLabel { get; set; }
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
            if (RenderCoordinates == null || RenderCoordinates.Length < 4) return;
            var pathItem = new PathRenderItem(ChartRenderer.Plotarea.Rectangle);
            pathItem.Commands.Add(new EPPlusImageRenderer.PathCommand(PathCommandType.Move, RenderCoordinates));
            pathItem.Style.FillColor = "none";
            pathItem.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _trendline.Border, Chart.StyleManager.Style?.Trendline.BorderReference.Color, true, GetDefaultBorderColor, 0.75);
            pathItem.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, _trendline.Effect);
            renderItems.Add(pathItem);
        }

        private void CreateRenderCoordinates()
        {
            var isBar = _chartType.IsTypeBar();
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

            var categoryCount = _xSerieNumeric.Count;   //Includes forwarded categories, as on the axis.
            var coordinates = new List<double>();
            foreach (var c in Coordinates)
            {
                if (isBar)
                {
                    //Horizontal bars: category 1 is at the bottom (vertical category positions are 0-based from the top).
                    coordinates.Add(valAxis.GetPositionInPlotarea(c.Y));
                    coordinates.Add(catAxis.GetPositionInPlotarea(categoryCount - c.X));
                }
                else
                {
                    coordinates.Add(catAxis.GetPositionInPlotarea(c.X));
                    coordinates.Add(valAxis.GetPositionInPlotarea(c.Y));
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
        /// <summary>
        /// Formats a number as Excel's General format in a trendline label: at most 6 characters,
        /// e.g. 2601,4 / 172,22 / 0,0578 / 1.
        /// </summary>
        private static string FormatGeneral(double value)
        {
            var abs = Math.Abs(value);
            string s;
            if (abs == 0)
            {
                s = "0";
            }
            else if (abs >= 99999.5 || abs < 0.00005)
            {
                s = abs.ToString("0.####E+00");   //Too long for 6 characters: Excel switches to scientific.
            }
            else
            {
                var intDigits = abs < 1 ? 1 : (int)Math.Floor(Math.Log10(abs)) + 1;
                var decimals = Math.Max(0, 5 - intDigits);   //Integer digits + separator + decimals <= 6.
                s = Math.Round(abs, decimals).ToString("0." + new string('#', Math.Max(decimals, 1)));
            }
            return value < 0 ? "-" + s : s;
        }
    }
}