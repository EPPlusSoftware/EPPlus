using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Graphics;
using EPPlus.Graphics.Geometry;
using EPPlus.Graphics.TransformPrimitives;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.DataLabels;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Logical;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Utilities;
using OfficeOpenXml.Style;
using OfficeOpenXml.Style.XmlAccess;
using OfficeOpenXml.Utils.Drawing;
using OfficeOpenXml.Utils.EnumUtils;
using OfficeOpenXml.Utils.String;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace EPPlus.Export.ImageRenderer.RenderItems.SvgItem
{
    internal class SvgDataLabelPoint : ChartDrawingObjectWithBackground
    {
        bool _hasManualLayout = false;
        bool _hasLeaderLines = false;
        bool _haveAdjustedForIcon = false;
        bool _renderConnectionPointLines = false;

        private DrawingTextBox _txtBox;
        BoundingBox _parentPoint;
        List<LineRenderItem> _leaderLines = new List<LineRenderItem>();
        Coordinate _manualLayoutOffset = new Coordinate (0, 0);
        PointLines _connectionPointLines;

        eLabelPosition _labelPosition;

        internal eLabelPosition labelPosition { get { return _labelPosition; } }

        internal Rect GlobalTextBounds
        { 
            get 
            {
                var glbl = _txtBox.TextBody.GetGlobalBoundingbox();
                glbl.Bottom = glbl.Top + _txtBox.TextBody.GroupHeight - _txtBox.TopMargin - _txtBox.BottomMargin;
                glbl.Right = glbl.Left + _txtBox.TextBody.GroupWidth - _txtBox.LeftMargin/2d;
                return glbl; 
            } 
        }

        internal double CounterRotation = double.NaN;

        internal override Color? DefaultFillColor { get; }

        internal override Color? DefaultBorderColor => null;

        public GroupRenderItem DataLabelPointContainer { get; private set; }

        private GroupRenderItem _contentGroup { get; set; }

        //public SvgChartDataLabelStandard(DrawingChart chart, string dataLabelText) : base(chart)
        //{
        //    var txtBox = new SvgTextBox(chart, chart.Bounds, chart.Bounds);
        //    txtBox.AddText(0, dataLabelText);
        //}

        //public SvgChartDataLabelStandard(DrawingChart chart, ExcelChartDataLabelStandard standard, SvgTextBox txtBox) : base(chart)
        //{
        //    HasLegendKey = standard.ShowLegendKey;
        //    TxtBox = txtBox;
        //}

        public SvgDataLabelPoint(ChartRenderer chart, ExcelChartDataLabel standard, Color? defaultFillColor = null) : base(chart)
        {
            DefaultFillColor = defaultFillColor.HasValue ? defaultFillColor : Color.Transparent;
            _labelPosition = GetDefaultPositionBasedOnChartType(standard);
            DataLabelPointContainer = new GroupRenderItem(chart.Bounds);

            _contentGroup = new GroupRenderItem(DataLabelPointContainer);
            _contentGroup.Name = "ContentGrp";

            Rectangle = new RectRenderItem(_contentGroup);
            Rectangle.Name = "Datapoint_Rect";
            Rectangle.Style.FillColor = "none";

            var txtbody = standard.TextBody;
            var paras = standard.TextBody.Paragraphs;
        }

        eLabelPosition GetDefaultPositionBasedOnChartType(ExcelChartDataLabel standardDatalabel)
        {
            if(standardDatalabel.Position == eLabelPosition.BestFit && ChartRenderer.Chart.IsTypePie() == false)
            {
                switch (ChartRenderer.Chart.ChartType)
                {
                    case eChartType.BarClustered:
                    case eChartType.ColumnClustered:
                        return eLabelPosition.OutEnd;
                    case eChartType.BarStacked:
                    case eChartType.BarStacked100:
                    case eChartType.ColumnStacked:
                    case eChartType.ColumnStacked100:
                        return eLabelPosition.Center;
                    case eChartType.Line:
                    case eChartType.LineStacked:
                    case eChartType.LineStacked100:
                    case eChartType.LineMarkers:
                    case eChartType.LineMarkersStacked:
                    case eChartType.LineMarkersStacked100:
                    case eChartType.XYScatterLines:
                    case eChartType.Bubble:
                        return eLabelPosition.Right;
                    case eChartType.StockHLC:
                    case eChartType.StockVOHLC:
                    case eChartType.StockVHLC:
                    case eChartType.StockOHLC:
                        return eLabelPosition.Left;
                    case eChartType.Pie:
                    case eChartType.PieExploded:
                    case eChartType.PieOfPie:
                    case eChartType.BarOfPie:
                        //Might happen for some pie types otherwise Handled by the else below
                        return standardDatalabel.Position;
                    default:
                        throw new InvalidOperationException($"The chart type '{ChartRenderer.Chart.ChartType}' has not yet been implemented for Svg Datalabels");
                }
            }
            else
            {
                return standardDatalabel.Position;
            }
        }

        RenderItem _seriesIcon = null;

        internal void AddSeriesIcon(RenderItem seriesIcon)
        {
            var iconWidth = seriesIcon.Width;
            var iconHeight = seriesIcon.Height;

            _seriesIcon = seriesIcon;
            _seriesIcon.Name = "seriesIcon_" + DataLabelPointContainer.Name;
            _seriesIcon.Parent = DataLabelPointContainer;

            if (_haveAdjustedForIcon == false)
            {
                var origTxtBoxLeft = _txtBox.TextBody.Left;
                var originalTxtBoxWidth = _txtBox.TextBody.Width;
                _txtBox.Left += iconWidth;
                _seriesIcon.Left -= 0.75d;
                _contentGroup.Width += iconWidth + 0.75d;
                LeftMargin = iconWidth - 0.75d;
                _contentGroup.Left += LeftMargin;

                //var txtBoxWidth = Math.Abs(_txtBox.TextBody.GlobalLeft - _txtBox.TextBody.GlobalRight);
                //_txtBox.TextBody.MaxWidth = _txtBox.TextBody.MaxWidth - (iconWidth + 0.75d + LeftMargin);
                //if (txtBoxWidth > _txtBox.TextBody.MaxWidth)
                //{
                //    _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                //    _txtBox.TextBody.RecalculateParagraphs();
                //    var netChangeTxtBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;

                //    _contentGroup.Width += netChangeTxtBoxWidth;
                //}
                //_contentGroup.Left -= iconWidth + 0.75d;
                //It seems there is a hard-coded margin in excel of about 4.5pt (6px)

                //Increase width by iconWidth + right margin of icon
                //_contentGroup.Width += iconWidth + 2.25d;
                //Move the starting bounds to origin point since width increased by that much
                //LeftMargin = 2.25d;
                //DataLabelPointContainer.Left += 4.5d;

                //Excel appears to simply add icon width rightwards after applying everything else instead of truly considering the icon
                //it only considers the new location of the Textbox with Its margins for bestfit
                //LeftMargin += 2.25d + iconWidth;

                ////Hardcoded top margin
                //_contentGroup.Height += iconHeight + 1.4173228346d;
                //TopMargin -= 1.4173228346d + 3d;
                //_txtBox.Top += iconHeight;

                _haveAdjustedForIcon = true;
            }
        }

        internal double limitTop { get; private set; }
        internal double limitBottom { get; private set; }

        double localRotation = 0;

        string _dlblSeparator;

        List<string> dlblStrings = new List<string>();

        internal void ImportDataLabel(ExcelChartStandardSerie serie, ExcelChartDataLabel dataLabel, object xValue, object yValue, ExcelDrawingParagraph defaultParagraph, BoundingBox maxBounds, BoundingBox defaultMargins, double? summedYValue)
        {
            string finalString = "";

            _dlblSeparator = string.IsNullOrEmpty(dataLabel.Separator) ? ", " : dataLabel.Separator;

            if (dataLabel.HasNoText)
            {
                if (dataLabel.ShowSeriesName)
                {
                    var idx = Array.IndexOf(serie._chart.Series.ToArray(), serie);
                    dlblStrings.Add(serie.GetHeaderText(idx));
                }

                var numDecimals = 6;
                if (dataLabel.ShowCategory)
                {
                    if (xValue.IsNumeric())
                    {
                        if (string.IsNullOrEmpty(dataLabel.Format) == false)
                        {
                            var nf = new ExcelFormatTranslator(dataLabel.Format, 0);
                            xValue = ValueToTextHandler.FormatValue((double)xValue, false, nf, null, out bool isValidFormat);
                        }
                        else
                        {
                            xValue = Math.Round((double)xValue, numDecimals);
                        }
                    }
                    dlblStrings.Add(xValue.ToString());
                }
                if (dataLabel.ShowValue)
                {
                    if (yValue != null)
                    {
                        if (yValue.IsNumeric())
                        {
                            if (string.IsNullOrEmpty(dataLabel.Format) == false)
                            {
                                var nf = new ExcelFormatTranslator(dataLabel.Format, 0);
                                yValue = ValueToTextHandler.FormatValue((double)yValue, false, nf, null, out bool isValidFormat);
                            }
                            else
                            {
                                yValue = Math.Round((double)yValue, numDecimals);
                            }
                        }
                        dlblStrings.Add(yValue.ToString());
                    }
                }
                if (dataLabel.ShowPercent)
                {
                    if (summedYValue != null)
                    {
                        double percent = ConvertUtil.GetValueDouble(yValue) / summedYValue.Value;
                        percent *= 100;
                        dlblStrings.Add($"{Math.Round(percent, 0)}%");
                    }
                }

                for (int j = 0; j < dlblStrings.Count; j++)
                {
                    finalString += dlblStrings[j];
                    if (j != dlblStrings.Count - 1)
                    {
                        finalString += _dlblSeparator;
                    }
                }
            }
            else
            {
                finalString = dataLabel.Text;
            }

            var txtBox = new DrawingTextBox(ChartRenderer.RenderContext, Chart, _contentGroup, DefaultFonts2007Style.DataLabels, maxBounds.Width, maxBounds.Height);
            txtBox.TextBody.Style.FillColor = "#" + ChartRenderer.GetDefaultFontColor().Value.ToColorString();
            //txtBox.Left += _contentGroup.Left;
            //txtBox.Top += _contentGroup.Top;
            txtBox.ImportTextBodyAndParagraphs(dataLabel.TextBody, false);

            txtBox.TextBody.Top = 0;
            txtBox.TextBody.AutoSize = true;

            if (txtBox.TextBody.Paragraphs.Count == 0)
            {
                if (defaultParagraph == null)
                {
                    //Default font size for an item within a drawing is 10pt if unspecified
                    var rtItem = new RichTextFormatSimple(finalString, "Aptos Narrow", 10f);
                    rtItem.FontColor = Color.Black;
                    txtBox.TextBody.AddParagraph(rtItem);
                    txtBox.TextBody.Paragraphs[0].HorizontalAlignment = TextAlignment.Center;
                }
                else
                {
                    txtBox.ImportParagraph(defaultParagraph, 0, finalString);
                    txtBox.TextBody.Paragraphs[0].HorizontalAlignment = TextAlignment.Center;
                }
                //txtBox.TextBody.AddParagraph(0, finalString);
            }
            else if (txtBox.TextBody.Paragraphs.Count == 1)
            {
                txtBox.ImportParagraph(dataLabel.TextBody.Paragraphs[0], 0, finalString);
                //Remove dummy paragraph added by ImportTextBody
                txtBox.TextBody.Paragraphs.RemoveAt(0);
                txtBox.TextBody.ChildObjects.RemoveAt(0);
                txtBox.TextBody.Paragraphs[0].Top = 0;
            }

            //Ensure nothing has defaulted to 11
            foreach(var paragraph in txtBox.TextBody.Paragraphs)
            {
                if(paragraph.DefaultParagraphFont.Size == 11f)
                {
                    paragraph.DefaultParagraphFont.Size = 10f;
                }
            }

            if(dataLabel.TextBody.Rotation != null)
            {
                localRotation = dataLabel.TextBody.Rotation.Value;
            }

            txtBox.TextBody.RecalculateParagraphs();

            if (txtBox.LeftMargin == 0)
            {
                txtBox.LeftMargin = defaultMargins.Left;
                txtBox.RightMargin = defaultMargins.Width;
                txtBox.TopMargin = defaultMargins.Top;
                txtBox.BottomMargin = defaultMargins.Height;
            }

            ////Txtbox is Broken. Workaround
            //txtBox.Left += txtBox.LeftMargin;
            //txtBox.Top += txtBox.TopMargin;

            //Center the textbox at the origin point
            _contentGroup.Left -= txtBox.Rectangle.Width / 2;
            _contentGroup.Top -= txtBox.Rectangle.Height / 2;

            //Set initial width and height to content
            _contentGroup.Width = txtBox.Rectangle.Width;
            _contentGroup.Height = txtBox.Rectangle.Height;

            _txtBox = txtBox;
            _txtBox.Rectangle.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, dataLabel.Fill, null, UserSpaceSettings.ObjectBoundingBox, DefaultFillColor);

            //Border should be decided by series if it has no specified color of its own
            //Therefore it is not set here unless specified as we set a fill color on the group it belongs to
            //If there is no series to inherit from we should apply the default by setting it here
            if(dataLabel.Border.Fill.Color.IsEmpty == false || serie == null)
            {
                _txtBox.Rectangle.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, dataLabel.Border, ChartRenderer.Chart.StyleManager.Style?.DataLabel.BorderReference.Color, dataLabel.Border.IsEmpty, () => Color.Transparent, 0.75);
            }
            if (dataLabel.Font.IsEmpty == false)
            {
                txtBox.TextBody.FontColorString = "#" + dataLabel.Font.Color.ToColorString();
            }

            _labelPosition = GetDefaultPositionBasedOnChartType(dataLabel);

            if (dataLabel is ExcelChartDataLabelItem)
            {
                var individualLabel = dataLabel as ExcelChartDataLabelItem;

                if (individualLabel.Fill.IsEmpty == false)
                {
                    _txtBox.Rectangle.Style.FillColor = "#" + individualLabel.Fill.Color.ToColorString();
                }

                if (individualLabel.Layout != null && individualLabel.Layout.HasLayout)
                {
                    _hasManualLayout = true;
                    var rect = GetRectFromManualLayout(ChartRenderer, individualLabel.Layout);

                    _contentGroup.Left += rect.Left;
                    _contentGroup.Top += rect.Top;

                    _manualLayoutOffset = new Coordinate(rect.Left, rect.Top);

                    if (rect.Width != 0)
                    {
                        _contentGroup.Width = rect.Width;
                    }
                    if (rect.Height != 0)
                    {
                        _contentGroup.Height = rect.Height;
                    }

                    if (dataLabel.ShowLeaderLines)
                    {
                        _hasLeaderLines = true;
                    }
                }
            }
        }

        private int GetClosestConnectionPointCoordinateIndex(Coordinate originPoint)
        {
            double smallestDist = double.MaxValue;
            int i = 0;
            int smallestIndex = 0;

            foreach (var line in _connectionPointLines.RenderLines)
            {
                line.X1 = originPoint.X;
                line.Y1 = originPoint.Y;

                var w = Math.Abs(line.X2 - line.X1);
                var h = Math.Abs(line.Y2 - line.Y1);

                //Use pythagoran theorem to get diagonal distance
                var totalDist = Math.Sqrt(Math.Pow(w, 2) + Math.Pow(h, 2));

                if (totalDist < smallestDist)
                {
                    smallestDist = totalDist;
                    smallestIndex = i;
                }
                i++;
            }

            return smallestIndex;
        }

        private void SetPositionBasic(BoundingBox point, eLabelPosition basicPosition)
        {
            switch (basicPosition)
            {
                //case eLabelPosition.Center:
                //    Bounds.Left = dataLabelCenter.X;
                //    Bounds.Top = dataLabelCenter.Y;
                //    break;
                case eLabelPosition.Left:
                    _contentGroup.Left -= (_txtBox.Width/2) + (point.Width / 2d) - LeftMargin;
                    break;
                case eLabelPosition.Right:
                case eLabelPosition.BestFit:
                    _contentGroup.Left += (_txtBox.Width / 2d) + point.Width + LeftMargin;
                    break;
                case eLabelPosition.Top:
                    _contentGroup.Top -= (point.Height + _txtBox.Height) / 2d;
                    break;
                case eLabelPosition.Bottom:
                    _contentGroup.Top += (point.Height + _txtBox.Height) / 2d;
                    break;
                default:
                    throw new InvalidOperationException($"The datalabel position entered in SetPositionBasic: '{basicPosition}' is not a basic position");
            }
        }


        RectRenderItem originPointRect;
        RectRenderItem basePositionRect;
        RectRenderItem endPositionRect;
        RectRenderItem centerPositionRect;
        RectRenderItem maxBoundsCircle;
        RectRenderItem endPointCircle;


        private RectRenderItem GenerateDebugRenderItem(BoundingBox parent, string fillColor)
        {
            var pointRect = new RectRenderItem(parent);
            pointRect.Width = 10d;
            pointRect.Height = 10d;
            pointRect.Style.FillColor = fillColor;
            pointRect.Left = -5d;
            pointRect.Top = -5d;
            return pointRect;
        }


        private void CreateDebugPoints(Transform basePoint, Transform endPoint, Transform centerPoint, BoundingBox maxboundStart)
        {
            originPointRect = GenerateDebugRenderItem(_parentPoint, "darkRed");
            basePositionRect = GenerateDebugRenderItem(_parentPoint, "darkGreen");
            basePositionRect.Left += basePoint.LocalPosition.X;
            basePositionRect.Top += basePoint.LocalPosition.Y;
            endPositionRect = GenerateDebugRenderItem(_parentPoint, "darkBlue");
            endPositionRect.Left += endPoint.LocalPosition.X;
            endPositionRect.Top += endPoint.LocalPosition.Y;
            endPositionRect.Style.BorderWidth = 2d;
            endPositionRect.Style.BorderColor = "cyan";
            centerPositionRect = GenerateDebugRenderItem(_parentPoint, "Purple");
            centerPositionRect.Left += centerPoint.LocalPosition.X;
            centerPositionRect.Top += centerPoint.LocalPosition.Y;

            if(maxboundStart != null)
            {
                maxBoundsCircle = GenerateDebugRenderItem(_parentPoint, "Red");
                maxBoundsCircle.Left += maxboundStart.LocalPosition.X;
                maxBoundsCircle.Top += maxboundStart.LocalPosition.Y;

                endPointCircle = GenerateDebugRenderItem(_parentPoint, "Yellow");
                endPointCircle.Left += maxboundStart.LocalPosition.X - maxboundStart.Width;
                endPointCircle.Top += maxboundStart.LocalPosition.Y - maxboundStart.Height;
            }
        }

        private void ApplyBestFitExtraMargin(Vector2 direction, bool reverseDirection, double margin = 2.2d)
        {
            if (reverseDirection)
            {
                direction *= -1;
            }

            //Ensure vector is normalized
            var directionOnly = direction / direction.Length;
            _contentGroup.Position += directionOnly * margin;
        }



        private void SetAdjustedTextBoxPosition(Vector2 direction, bool reverseDirection)
        {
            //Ensure vector is normalized
            var directionOnly = direction / direction.Length;

            double percentWidth;
            double percentHeight;

            if (reverseDirection)
            {
                directionOnly *= -1;
            }

            //At 0.5 direction we have diagonal "maximum distance"
            //We want to create a system where 0.5 is 100% distance And where 1 is 100% distance.
            //Both going towards zero and going towards 1 shrinks the total distance compared to the maximum at 0.5
            //When horizontal we are at 100% width and 0% height and vice versa
            //No matter negative or positive if a direction value is over 0.5 then we use the entire value.
            percentWidth = Math.Abs(directionOnly.X) >= 0.5d ? 1d : Math.Abs(directionOnly.X) * 2;
            percentHeight = Math.Abs(directionOnly.Y) >= 0.5d ? 1d : Math.Abs(directionOnly.Y) * 2;

            //Only half the rect can be outside as it is centered on the point
            var rectWidth = (_contentGroup.Width / 2d);
            var rectHeight = (_contentGroup.Height / 2d);
            double actualDistance;

            //The furthest we Might have to move if both directions contain a value of 0.5 (sign does not matter)
            //Then the distance to move would be the diagonal between width and height
            double MaxPossibleDistance = Math.Sqrt(Math.Pow(rectWidth, 2d) + Math.Pow(rectHeight, 2d));

            double triangleWidth = rectWidth * percentWidth;
            double triangleHeight = rectHeight * percentHeight;

            //Calculate diagonal between two sides using basic trig
            actualDistance = Math.Sqrt(Math.Pow(triangleWidth, 2d) + Math.Pow(triangleHeight, 2d));

            _contentGroup.Position += directionOnly * actualDistance;
        }

        private void SetInOut(Vector2 direction, Vector2 translation, bool reverseDirection)
        {
            //Translate to the translation point
            _contentGroup.Position += translation;
            SetAdjustedTextBoxPosition(direction, reverseDirection);
        }

        private void AdjustPositionIfOutsideChartAndNotManualLayout()
        {
            //If there is a manual layout assume this was intentional
            if(_hasManualLayout == false)
            {
                var gLeft = _contentGroup.GlobalLeft;
                var gTop = _contentGroup.GlobalTop;

                var chartBounds = ChartRenderer.ChartArea.Rectangle;
                var plotBounds = ChartRenderer.GetPlotAreaTop();

                var chartMinY = ChartRenderer.ChartArea.Rectangle.GlobalTop;
                var chartMinX = chartBounds.Position.X - ChartRenderer.Plotarea.LeftMargin;

                if (gTop < chartMinY)
                {
                    _contentGroup.Position = new Vector2(_contentGroup.Position.X - (ChartRenderer.Plotarea.LeftMargin/2d), chartMinY);
                }
                if (gLeft < chartMinX)
                {
                    _contentGroup.Position = new Vector2(chartMinX, _contentGroup.Position.Y);
                }
            }
        }

        private void AdjustLeaderLinesForManualLayout()
        {
            if (_hasManualLayout)
            {
                if (_hasLeaderLines)
                {
                    //With origin in top left of current bounds get the connection points
                    var cPoints = new ConnectionPointsMiddle(0, 0, _contentGroup.Width, _contentGroup.Height);

                    //Ready to draw the lines so that we can visualize the distances to each point
                    _connectionPointLines = new PointLines(ChartRenderer, _contentGroup, cPoints);

                    //Adjust if there is a margin
                    _connectionPointLines.Rectangle.Left += LeftMargin;
                    _connectionPointLines.UpdateLines();

                    //Get the offset between those points and the origin point
                    var offsetToParentPoint = new Coordinate(-(_contentGroup.Left + LeftMargin), -(_contentGroup.Top + TopMargin));

                    //Calculate closest point
                    var index = GetClosestConnectionPointCoordinateIndex(offsetToParentPoint);

                    _leaderLines.Clear();

                    double xOffset = 0;
                    if (index == 0 || index == 2)
                    {
                        //If Left or Right
                        //Add extra 7 px (5.25pt) line to the given side
                        var extraLine = new LineRenderItem(ChartRenderer.Bounds);

                        xOffset += index == 0 ? -5.25d : 5.25d;

                        extraLine.X1 = _connectionPointLines.ConnectionPoints.Points[index].X + LeftMargin;
                        extraLine.Y1 = _connectionPointLines.ConnectionPoints.Points[index].Y;
                        extraLine.Y2 = _connectionPointLines.ConnectionPoints.Points[index].Y;
                        extraLine.X2 = extraLine.X1 + xOffset;

                        extraLine.Style.BorderColor = "gray";
                        extraLine.Style.BorderWidth = 0.5;

                        _leaderLines.Add(extraLine);

                        
                        _seriesIcon?.Left += -xOffset + LeftMargin;
                        _txtBox.Left += -xOffset + LeftMargin;
                    }
                    var mainLine = new LineRenderItem(ChartRenderer.Bounds);
                    mainLine.X1 = _connectionPointLines.ConnectionPoints.Points[index].X + xOffset + LeftMargin;
                    mainLine.Y1 = _connectionPointLines.ConnectionPoints.Points[index].Y;
                    mainLine.X2 = offsetToParentPoint.X + LeftMargin;
                    mainLine.Y2 = offsetToParentPoint.Y;

                    mainLine.Style.BorderColor = "gray";
                    mainLine.Style.BorderWidth = 0.5;
                    _leaderLines.Add(mainLine);
                }
            }
        }

        /// <summary>
        /// 
        /// </summary>
        internal void SetShapeDimensions(Transform basePoint, Transform endPoint, PieSliceTransform maxBoundsPieSlice = null)
        {
            if(basePoint.Parent != endPoint.Parent)
            {
                throw new InvalidOperationException("basePoint and endPoint have different parents. " +
                    "Please ensure that they share the same parent");
            }

            //--- Set parent point ---
            _parentPoint = new BoundingBox();
            _parentPoint.Parent = basePoint.Parent.Parent;
            _parentPoint.Left = basePoint.Parent.LocalPosition.X;
            _parentPoint.Top = basePoint.Parent.LocalPosition.Y;
            DataLabelPointContainer.Position = new Vector2(_parentPoint.GlobalLeft, _parentPoint.GlobalTop);
            //---

            //--- Calculate vectors and center point ---
            var endVector = endPoint.LocalPosition;
            var baseVector = basePoint.LocalPosition;

            var endToBaseVector = baseVector - endVector;
            var centerVector = endToBaseVector * 0.5d;

            //Translate from end point towards base point by 50% to find the center point
            Transform centerPoint = new Transform(endPoint.LocalPosition + centerVector, endPoint.LocalPosition + centerVector);
            centerPoint.Parent = basePoint.Parent;
            //--- 

            //At this point our _contentGroup globally is centered on the top-left of the object.
            //And endVector is the top center position.

            //--- Visualize positions for debugging purposes
            //CreateDebugPoints(basePoint, endPoint, centerPoint, maxBoundsPieSlice);
            //---

            switch (_labelPosition)
            {
                case eLabelPosition.Center:
                    _contentGroup.Left += centerPoint.LocalPosition.X;
                    _contentGroup.Top += centerPoint.LocalPosition.Y;
                    break;
                case eLabelPosition.Left:
                    SetPositionBasic(_parentPoint, _labelPosition);
                    break;
                case eLabelPosition.Right:
                    SetPositionBasic(_parentPoint, _labelPosition);
                    break;
                case eLabelPosition.Top:
                    SetPositionBasic(_parentPoint, _labelPosition);
                    break;
                case eLabelPosition.Bottom:
                    SetPositionBasic(_parentPoint, _labelPosition);
                    break;
                case eLabelPosition.InBase:
                    SetInOut(endToBaseVector, basePoint.LocalPosition, true);
                    break;
                case eLabelPosition.InEnd:
                    SetInOut(endToBaseVector, endPoint.LocalPosition, false);
                    break;
                case eLabelPosition.OutEnd:
                    SetInOut(endToBaseVector, endPoint.LocalPosition, true);
                    break;
                //Only available in charts that include pie chart
                case eLabelPosition.BestFit:
                    //Try to fit within object if possible. If not then as close to it as possible?

                    limitTop = maxBoundsPieSlice.GlobalTop;
                    limitBottom = maxBoundsPieSlice.GlobalBottom;

                    var startDegrees = maxBoundsPieSlice.StartDegrees - 90;
                    var endDegrees = startDegrees + maxBoundsPieSlice.Degrees;

                    //var labelVector = new Vector2(_txtBox.Width, _txtBox.Height);
                    //bool CanFitWidth = _txtBox.Width < Math.Abs(endToBaseVector.X);
                    //bool CanFitHeight = _txtBox.Height < Math.Abs(endToBaseVector.Y);

                    double txtBodyWidth = _txtBox.TextBody.Width;

                    var res = FitterSimple.FindBestFit(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, txtBodyWidth, _txtBox.TextBody.Height, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y);

                    bool textFits = res.Fits;

                    double maxW = FitterSimple.FindMaxWidth(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Height, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y, out var wrapFit);

                    if (!res.Fits)
                    {
                        if (maxW > 0)
                        {
                            var originalTxtBoxHeight = _txtBox.TextBody.Height;
                            var originalTxtBoxWidth = _txtBox.TextBody.Width;
                            double netChangeTextBoxHeight = 0;
                            double netChangeTextBoxWidth = 0;

                            //Excel fix
                            maxW += 2d;

                            var origMaxW = _txtBox.TextBody.MaxWidth;
                            _txtBox.TextBody.MaxWidth = maxW;
                            //Setting horizontalAlignment forces recalc of wrap
                            _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                            _txtBox.TextBody.RecalculateParagraphs();

                            netChangeTextBoxHeight = _txtBox.TextBody.Height - originalTxtBoxHeight;

                            var maxH = FitterSimple.FindMaxHeight(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Width, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y, out var wrapFit2);


                            if (_txtBox.TextBody.Width > maxW || _txtBox.TextBody.Height > maxH)
                            {
                                //try another iteration
                                maxW = FitterSimple.FindMaxWidth(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Height, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y, out var wrapFit3);
                                //Excel fix
                                maxW += 2d;

                                _txtBox.TextBody.MaxWidth = maxW;
                                //Setting horizontalAlignment forces recalc of wrap
                                _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                                _txtBox.TextBody.RecalculateParagraphs();

                                maxH = FitterSimple.FindMaxHeight(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Width, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y, out var wrapFit4);

                                netChangeTextBoxHeight = _txtBox.TextBody.Height - originalTxtBoxHeight;
                            }

                            if (_txtBox.TextBody.Width > maxW || _txtBox.TextBody.Height > maxH)
                            {
                                textFits = false;

                                //Reset and wrap to original max width
                                _txtBox.TextBody.MaxWidth = origMaxW;
                                //Setting horizontalAlignment forces recalc of wrap
                                _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                                _txtBox.TextBody.RecalculateParagraphs();
                            }
                            else
                            {
                                //res = FitterSimple.FindBestFit(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Width, _txtBox.TextBody.Height, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y);

                                if (_seriesIcon != null)
                                {
                                    maxW = maxW - (_seriesIcon.Width + 0.75d + LeftMargin + _txtBox.RightMargin);

                                    _txtBox.TextBody.MaxWidth = maxW;
                                    //Setting horizontalAlignment forces recalc of wrap
                                    _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                                    _txtBox.TextBody.RecalculateParagraphs();


                                    maxH = FitterSimple.FindMaxHeight(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Width, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y, out var wrapFit5);

                                    if (_txtBox.TextBody.Width > maxW || _txtBox.TextBody.Height > maxH)
                                    {
                                        //try another iteration
                                        maxW = FitterSimple.FindMaxWidth(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Height, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y, out var wrapFit6);

                                        _txtBox.TextBody.MaxWidth = maxW;
                                        //Setting horizontalAlignment forces recalc of wrap
                                        _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                                        _txtBox.TextBody.RecalculateParagraphs();

                                        maxH = FitterSimple.FindMaxHeight(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Width, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y, out var wrapFit7);

                                        netChangeTextBoxHeight = _txtBox.TextBody.Height - originalTxtBoxHeight;
                                    }
                                }

                                res = FitterSimple.FindBestFit(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Width, _txtBox.TextBody.Height, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y);

                                //if(res.Fits)
                                //{
                                //    _contentGroup.Left = -_contentGroup.Parent.Position.X - _txtBox.LeftMargin - _txtBox.RightMargin + res.CenterX - (_txtBox.TextBody.Width / 2);
                                //    _contentGroup.Top = -_contentGroup.Parent.Position.Y - _txtBox.TopMargin + res.CenterY - (_txtBox.TextBody.Height / 2);

                                //    //_contentGroup.Top -= netChangeTextBoxHeight;
                                //    //netChangeTextBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;
                                //    //_contentGroup.Left -= netChangeTextBoxWidth;
                                //    return;
                                //}
                                //_contentGroup.Top -= netChangeTextBoxHeight;
                                //netChangeTextBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;
                                //_contentGroup.Left -= netChangeTextBoxWidth;
                                textFits = res.Fits;
                            }
                            // wrap/truncate the text to maxW, place it at (wrapFit.CenterX, wrapFit.CenterY)
                        }
                    }



                    //if(res.Fits == false)
                    //{
                    //    _txtBox.TextBody.MaxWidth = maxSize.Width;
                    //    _txtBox.TextBody.MaxHeight = maxSize.Height;

                    //    if (_seriesIcon != null)
                    //    {
                    //        var txtBoxWidth = Math.Abs(_txtBox.TextBody.GlobalLeft - _txtBox.TextBody.GlobalRight);
                    //        _txtBox.TextBody.MaxWidth = _txtBox.TextBody.MaxWidth - (_seriesIcon.Width + 0.75d + LeftMargin + _txtBox.RightMargin);
                    //    }
                    //    //Setting horizontalAlignment forces recalc of wrap
                    //    _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                    //    _txtBox.TextBody.RecalculateParagraphs();
                    //    netChangeTxtBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;
                    //}

                    //var result = PieSliceTextFitter.FindBestFit(maxBoundsPieSlice.Circle.Radius, MConverter.DegreesToRadians(maxBoundsPieSlice.StartDegrees), MConverter.DegreesToRadians(maxBoundsPieSlice.EndDegrees), txtBodyWidth, _txtBox.TextBody.Height);

                    //var maxSize = PieSliceBestFitHelper.MaxSize(maxBoundsPieSlice.Circle.Radius, maxBoundsPieSlice.StartDegrees-90, maxBoundsPieSlice.EndDegrees-90, txtBodyWidth, _txtBox.TextBody.Height);

                    //if (_seriesIcon != null)
                    //{
                    //    maxW = maxW - (_seriesIcon.Width + 0.75d + LeftMargin + _txtBox.RightMargin);
                    //    //if(txtBodyWidth < _txtBox.TextBody.MaxWidth)
                    //    //{
                    //    //    _txtBox.TextBody.
                    //    //}
                    //}


                    //var textFits = PieSliceBestFitHelper.Fits(maxBoundsPieSlice.Circle.Radius, maxBoundsPieSlice.StartDegrees-90, maxBoundsPieSlice.EndDegrees-90, maxSize.Width, _txtBox.TextBody.Height);


                    //var maxSize = PieSliceBestFitHelper.MaxSize(maxBoundsPieSlice.Circle.Radius, maxBoundsPieSlice.StartDegrees, maxBoundsPieSlice.EndDegrees, txtBodyWidth, _txtBox.TextBody.Height);
                    //var wLine = PieSliceBestFitHelper.WidestLine(maxBoundsPieSlice.Circle.Radius, maxBoundsPieSlice.StartDegrees-90, maxBoundsPieSlice.EndDegrees-90, _txtBox.TextBody.Width, _txtBox.TextBody.Height);

                    bool shouldWrap = _txtBox.TextBody.Width > maxW;

                    //if(textFits == false)
                    //{
                    //    double netChangeTextBoxWidth2 = 0;
                    //    var originalTxtBoxWidth = _txtBox.TextBody.Width;
                    //    ////The text by itself fits but it may be shoved outside by legend/may need to be wrapped
                    //    _txtBox.TextBody.MaxWidth = maxBoundsPieSlice.Width;
                    //    _txtBox.TextBody.MaxHeight = maxBoundsPieSlice.Height;

                    //    if (_seriesIcon != null)
                    //    {
                    //        var txtBoxWidth = Math.Abs(_txtBox.TextBody.GlobalLeft - _txtBox.TextBody.GlobalRight);
                    //        _txtBox.TextBody.MaxWidth = _txtBox.TextBody.MaxWidth - (_seriesIcon.Width + 0.75d + LeftMargin + _txtBox.RightMargin);
                    //    }
                    //    //Setting horizontalAlignment forces recalc of wrap
                    //    _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                    //    _txtBox.TextBody.RecalculateParagraphs();
                    //    netChangeTextBoxWidth2 = _txtBox.TextBody.Width - originalTxtBoxWidth;

                    //    textFits = PieSliceBestFitHelper.Fits(maxBoundsPieSlice.Circle.Radius, maxBoundsPieSlice.StartDegrees, maxBoundsPieSlice.EndDegrees, _txtBox.TextBody.Width, _txtBox.TextBody.Height);
                    //}

                    //if(_txtBox.TextBody.Paragraphs != null && _txtBox.TextBody.Paragraphs[0].Lines[0].Text.Contains("Epsilon"))
                    //{
                    //    string test = "wait";
                    //}
                    if (textFits)
                    {
                        double netChangeTxtBoxWidth = 0;

                        //The text by itself fits but it may be shoved outside by legend/may need to be wrapped
                        //var originalTxtBoxWidth = _txtBox.TextBody.Width;
                        //if (shouldWrap)
                        //{
                        //    ////The text by itself fits but it may be shoved outside by legend/may need to be wrapped
                        //    _txtBox.TextBody.MaxWidth = maxW;
                        //    _txtBox.TextBody.MaxHeight = maxBoundsPieSlice.Height;

                        //    if (_seriesIcon != null)
                        //    {
                        //        var txtBoxWidth = Math.Abs(_txtBox.TextBody.GlobalLeft - _txtBox.TextBody.GlobalRight);
                        //        //_txtBox.TextBody.MaxWidth = _txtBox.TextBody.MaxWidth - (_seriesIcon.Width + 0.75d + LeftMargin + _txtBox.RightMargin);
                        //    }
                        //    //Setting horizontalAlignment forces recalc of wrap
                        //    _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                        //    _txtBox.TextBody.RecalculateParagraphs();
                        //    netChangeTxtBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;

                        //    res = FitterSimple.FindBestFit(maxBoundsPieSlice.Circle.Radius, startDegrees, endDegrees, _txtBox.TextBody.Width, _txtBox.TextBody.Height, maxBoundsPieSlice.Circle.Position.X, maxBoundsPieSlice.Circle.Position.Y);
                        //}


                        //if (_seriesIcon != null)
                        //{
                        //    var txtBoxWidth = Math.Abs(_txtBox.TextBody.GlobalLeft - _txtBox.TextBody.GlobalRight);
                        //    _txtBox.TextBody.MaxWidth = _txtBox.TextBody.MaxWidth - (_seriesIcon.Width + 0.75d + LeftMargin + _txtBox.RightMargin);
                        //}
                        ////Setting horizontalAlignment forces recalc of wrap
                        //_txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                        //_txtBox.TextBody.RecalculateParagraphs();
                        //netChangeTxtBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;

                        //contentGroup.Left -= netChangeTxtBoxWidth;

                        //bool canFitHalfWidth = _txtBox.TextBody.Width < maxBoundsPieSlice.Width/2d;
                        //bool canFitHalfHeight = _txtBox.TextBody.Height < maxBoundsPieSlice.Height/2d;
                        //maxBoundsPieSlice.Width
                        //_txtBox.TextBody.Width
                        //var startLeft =  maxBoundsPieSlice.LocalPosition.X;
                        //var startY = maxBoundsPieSlice.LocalPosition.Y;

                        //var endRight = maxBoundsPieSlice.LocalPosition.X - maxBoundsPieSlice.Width;
                        //var endY = maxBoundsPieSlice.LocalPosition.Y - maxBoundsPieSlice.Height;

                        if(_seriesIcon != null)
                        {
                            netChangeTxtBoxWidth = LeftMargin -_txtBox.RightMargin;
                        }

                        _contentGroup.Left = -_contentGroup.Parent.Position.X + netChangeTxtBoxWidth - _txtBox.LeftMargin + res.CenterX - _txtBox.TextBody.Width / 2;
                        _contentGroup.Top = -_contentGroup.Parent.Position.Y - _txtBox.TopMargin + res.CenterY - _txtBox.TextBody.Height / 2;


                        ////TODO: make input parameter in pie chart
                        //bool canFitInCenter = false;
                        //if (canFitInCenter)
                        //{
                        //    _contentGroup.Left += centerPoint.LocalPosition.X;
                        //    _contentGroup.Top += centerPoint.LocalPosition.Y;
                        //}
                        //else
                        //{
                        //    //Set inside End
                        //    SetInOut(endToBaseVector, endPoint.LocalPosition, false);
                        //    //ApplyBestFitExtraMargin(endToBaseVector, false, 5d);
                        //}

                        //_contentGroup.Width += netChangeTxtBoxWidth;

                        //var expectedLeft = res.CenterX - _contentGroup.Width * 0.5d;

                        //if(expectedLeft < _txtBox.TextBody.GlobalLeft)
                        //{
                        //    var dist = Math.Abs(_txtBox.TextBody.GlobalLeft - expectedLeft);
                        //    if(dist + _txtBox.Width > maxW)
                        //    {
                        //        var originalTxtBoxHeight = _txtBox.TextBody.Height;
                        //        double netChangeTextBoxHeight = 0;

                        //        ////The text by itself fits but it may be shoved outside by legend/may need to be wrapped
                        //        _txtBox.TextBody.MaxWidth = maxW - dist;
                        //        _txtBox.TextBody.MaxHeight = maxBoundsPieSlice.Height;

                        //        //Setting horizontalAlignment forces recalc of wrap
                        //        _txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                        //        _txtBox.TextBody.RecalculateParagraphs();

                        //        netChangeTextBoxHeight = _txtBox.TextBody.Height - originalTxtBoxHeight;
                        //        //netChangeTxtBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;
                        //    }
                        //}

                        //////The text by itself fits but it may be shoved outside by legend/may need to be wrapped
                        //var originalTxtBoxWidth = _txtBox.TextBody.Width;

                        //_txtBox.TextBody.MaxWidth = maxBoundsPieSlice.Width;
                        //_txtBox.TextBody.MaxHeight = maxBoundsPieSlice.Height;

                        //if (_seriesIcon != null)
                        //{
                        //    var txtBoxWidth = Math.Abs(_txtBox.TextBody.GlobalLeft - _txtBox.TextBody.GlobalRight);
                        //    _txtBox.TextBody.MaxWidth = _txtBox.TextBody.MaxWidth - (_seriesIcon.Width + 0.75d);
                        //}
                        ////Setting horizontalAlignment forces recalc of wrap
                        //_txtBox.TextBody.Paragraphs.ForEach(x => x.HorizontalAlignment = x.HorizontalAlignment);
                        //_txtBox.TextBody.RecalculateParagraphs();
                        //var netChangeTxtBoxWidth = _txtBox.TextBody.Width - originalTxtBoxWidth;
                        //_contentGroup.Width += netChangeTxtBoxWidth;
                    }
                    else
                    {
                        //Set outside end
                        SetInOut(endToBaseVector, endPoint.LocalPosition, true);
                        //ApplyBestFitExtraMargin(endToBaseVector, true, 5d);
                    }



                    break;
                default:
                    throw new InvalidOperationException($"The datalabel position {_labelPosition} has not been implemented yet");
            }

            AdjustLeaderLinesForManualLayout();
            AdjustPositionIfOutsideChartAndNotManualLayout();
        }

        internal void SetParentPoint(BoundingBox parentPoint)
        {
            //_parentPoint = new BoundingBox();
            //_parentPoint.Parent = parentPoint.Parent.Parent;
            //_parentPoint.Left = parentPoint.Parent.LocalPosition.X;
            //_parentPoint.Top = parentPoint.Parent.LocalPosition.Y;
            //DataLabelPointContainer.Position = new Vector2(_parentPoint.GlobalLeft, _parentPoint.GlobalTop);

            _parentPoint = parentPoint;
            ////Within plot area space add left and top of parent point
            ////putting the labels topLeft corner at the center position
            DataLabelPointContainer.Position = new Vector2(_parentPoint.GlobalLeft, _parentPoint.GlobalTop);

            //_labelPosition = eLabelPosition.Center;

            _contentGroup.Position = _parentPoint.Position;

            _contentGroup.Left -= _contentGroup.Width / 2d;
            _contentGroup.Top -= _contentGroup.Height / 2d;

            //var dataLabelCenter = new Vector2(DataLabelPointContainer.Left, DataLabelPointContainer.Top);

            //Take the rect from corner in center to content in center
            //_contentGroup.Left = 0;
            //_contentGroup.Top = 0;
            //_contentGroup.Left += _contentGroup.Width / 2d;
            //_contentGroup.Top += _contentGroup.Top / 2d;
            //_contentGroup.Top += _contentGroup.Top;
            switch (_labelPosition)
            {
                case eLabelPosition.Center:
                    break;
                case eLabelPosition.Left:
                    SetPositionBasic(parentPoint, _labelPosition);
                    break;
                case eLabelPosition.Right:
                case eLabelPosition.BestFit:
                    SetPositionBasic(parentPoint, _labelPosition);
                    break;
                case eLabelPosition.Top:
                    SetPositionBasic(parentPoint, _labelPosition);
                    break;
                case eLabelPosition.Bottom:
                    SetPositionBasic(parentPoint, _labelPosition);
                    break;
                default:
                    throw new InvalidOperationException($"The datalabel position {_labelPosition} has not been implemented yet");
            }

            //AdjustLeaderLinesForManualLayout();
            //AdjustPositionIfOutsideChartAndNotManualLayout();
        }

        private void AppendDebugBounds(List<Transform> renderItems)
        {
            var rect = new RectRenderItem(_contentGroup);
            rect.Left = LeftMargin;
            rect.Top = 0;
            rect.Width = _contentGroup.Width;
            rect.Height = _contentGroup.Height;

            rect.Style.FillColor = "red";
            rect.Style.FillOpacity = 0.2;
            renderItems.Add(rect);
        }

        public void PrepareForRenderAndAddToParent(Transform parent)
        {
            var titleItemOrigin = new TitleRenderItem("DataLabel originpoint/Data point position");
            titleItemOrigin.Parent = DataLabelPointContainer;
            //parentPointGroup.AddChildItem(titleItemOrigin);

            if (originPointRect != null)
            {
                DataLabelPointContainer.AddChildItem(originPointRect);
            }
            if (basePositionRect != null)
            {
                DataLabelPointContainer.AddChildItem(basePositionRect);
            }
            if (endPositionRect != null)
            {
                DataLabelPointContainer.AddChildItem(endPositionRect);
            }
            if (centerPositionRect != null)
            {
                DataLabelPointContainer.AddChildItem(centerPositionRect);
            }
            if (maxBoundsCircle != null)
            {
                DataLabelPointContainer.AddChildItem(maxBoundsCircle);
            }
            if (endPointCircle != null)
            {
                DataLabelPointContainer.AddChildItem(endPointCircle);
            }

            //renderItems.Add(parentPointGroup);

            //Rectangle.Left -= LeftMargin;
            Rectangle.Width = _contentGroup.Width;
            Rectangle.Height = _contentGroup.Height;

            var titleItem = new TitleRenderItem("DataLabel size adjustment + margin");
            _contentGroup.AddChildItem(titleItem);

            //parentPointGroup.ChildObjects.Add(group);

            _contentGroup.RotationPoint = new Graphics.TranformPoint(_txtBox.Left + (_txtBox.Width / 2), _txtBox.Top + (_txtBox.Height / 2));
            if(double.IsNaN(CounterRotation) == false)
            {
                _contentGroup.Rotation = CounterRotation;
            }
            //_txtBox._contentGroup.Parent = group;
            //_txtBox.TextBody.Parent = group;
            //_txtBox.AppendRenderItems(_contentGroup.ChildObjects);
            if(localRotation != 0)
            {
                _txtBox.Rotation = localRotation;
            }
            //_txtBox._contentGroup.Parent = group;
            //group.AddChild(_txtBox._contentGroup);
            //_txtBox.TextBody.Parent = group;
            //_txtBox.AppendRenderItems(group.ChildObjects);

            if (_renderConnectionPointLines)
            {
                if (_connectionPointLines != null)
                {
                    _connectionPointLines.AppendRenderItems(_contentGroup.ChildObjects);
                }
            }

            if (_seriesIcon != null)
            {
                var height = _contentGroup.Height;
                if (height == 0)
                {
                    height = _txtBox.Height;
                }
                //Currently series icon always has a y1 y2 of 2
                var iconGrp = new GroupRenderItem(_contentGroup);
                iconGrp.Name = "iconGrp_" + DataLabelPointContainer.Name;
                iconGrp.Left = -_seriesIcon.Left;

                if(_dlblSeparator != "\r\n"&& _dlblSeparator != "\n")
                {
                    iconGrp.Top = (height / 2) - 2;
                }
                else
                {
                    if(_txtBox.TextBody.Paragraphs.Count > 0 && _txtBox.TextBody.Paragraphs[0].Runs.Count > 0)
                    {
                        iconGrp.Top = _txtBox.TextBody.Paragraphs[0].Runs[0].Height - 2;
                    }
                    else
                    {
                        iconGrp.Top = (height / 2) - 2;
                    }
                }
                _seriesIcon.Parent = iconGrp;
            }

            if (_leaderLines != null && _leaderLines.Count > 0)
            {
                foreach (var line in _leaderLines)
                {
                    line.Parent = _contentGroup;
                    //group.ChildObjects.Add(line);
                }
            }

            parent.AddChild(DataLabelPointContainer);
        }

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            var titleItemOrigin = new TitleRenderItem("DataLabel originpoint/Data point position");
            titleItemOrigin.Parent = DataLabelPointContainer;
            //parentPointGroup.AddChildItem(titleItemOrigin);

            if (originPointRect != null)
            {
                DataLabelPointContainer.AddChildItem(originPointRect);
            }
            if (basePositionRect != null)
            {
                DataLabelPointContainer.AddChildItem(basePositionRect);
            }
            if (endPositionRect != null)
            {
                DataLabelPointContainer.AddChildItem(endPositionRect);
            }
            if (centerPositionRect != null)
            {
                DataLabelPointContainer.AddChildItem(centerPositionRect);
            }
            if (maxBoundsCircle != null)
            {
                DataLabelPointContainer.AddChildItem(maxBoundsCircle);
            }
            if (endPointCircle != null)
            {
                DataLabelPointContainer.AddChildItem(endPointCircle);
            }

            //renderItems.Add(parentPointGroup);

            var group = new GroupRenderItem(DataLabelPointContainer);
            group.Left = _contentGroup.Left;
            group.Top = _contentGroup.Top;

            var titleItem = new TitleRenderItem("DataLabel size adjustment + margin");
            group.AddChildItem(titleItem);

            //parentPointGroup.ChildObjects.Add(group);

            group.RotationPoint = new Graphics.TranformPoint(_txtBox.Left + (_txtBox.Width / 2), _txtBox.Top + (_txtBox.Height / 2));
            group.Rotation = CounterRotation;
            //_txtBox._contentGroup.Parent = group;
            //_txtBox.TextBody.Parent = group;
            _txtBox.AppendRenderItems(group.ChildObjects);
            //_txtBox._contentGroup.Parent = group;
            //group.AddChild(_txtBox._contentGroup);
            //_txtBox.TextBody.Parent = group;
            //_txtBox.AppendRenderItems(group.ChildObjects);

            if (_renderConnectionPointLines)
            {
                if (_connectionPointLines != null)
                {
                    _connectionPointLines.AppendRenderItems(group.ChildObjects);
                }
            }

            if (_seriesIcon != null)
            {
                var height = _contentGroup.Height;
                if (height == 0)
                {
                    height = _txtBox.Height;
                }
                //Currently series icon always has a y1 y2 of 2
                var iconGrp = new GroupRenderItem(group);
                iconGrp.Name = "iconGrp_" + DataLabelPointContainer.Name;
                iconGrp.Left = _seriesIcon.Left;
                iconGrp.Top = (height / 2) - 2;

                _seriesIcon.Parent = iconGrp;
            }

            if (_leaderLines != null && _leaderLines.Count > 0)
            {
                foreach (var line in _leaderLines)
                {
                    line.Parent = group;
                    //group.ChildObjects.Add(line);
                }
            }

            renderItems.Add(DataLabelPointContainer);
        }

        internal override Color? GetDefaultFillColor()
        {
            return DefaultFillColor;
        }

        internal override Color? GetDefaultBorderColor()
        {
            return DefaultBorderColor;
        }
    }
}
