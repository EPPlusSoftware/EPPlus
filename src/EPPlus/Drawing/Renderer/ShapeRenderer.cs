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
using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.ShapeDefinitions;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Export.ImageRenderer.Utils;
using EPPlus.Export.Utils;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using Vector2 = EPPlus.Graphics.Geometry.Vector2;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Utils.Drawing;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.Drawing.Renderer
{
    internal class ShapeRenderer : DrawingRenderer
    {
        /// <summary>
        /// Calculated shape textbox
        /// </summary>
        RectRenderItem InsetTextBox;

        RectRenderItem MarginTextBox;

        /// <summary>
        /// Textbox from memory
        /// </summary>
        public DrawingTextBody TextBody{ get; internal set; }

        public ShapeRenderer(ExcelShape shape, FontRenderTarget target)
            : this(shape, target, target == FontRenderTarget.Web)
        {
        }

        public ShapeRenderer(ExcelShape shape, FontRenderTarget target, bool substituteWebFonts)
            : base(shape, target, substituteWebFonts)
        {
            Initialize(shape);
        }

        /// <summary>
        /// Creates a renderer for svg output with the font options of <paramref name="options"/>.
        /// </summary>
        public ShapeRenderer(ExcelShape shape, SvgRenderOptions options)
            : base(shape, options)
        {
            Initialize(shape);
        }

        private void Initialize(ExcelShape shape)
        {
            var style = shape.Style;

            var parentBounds = shape.GetBoundingBox();
            var shapeGroup = new GroupRenderItem(parentBounds, 0);
            shapeGroup.Name = "ShapeGroup";
            shapeGroup.GroupDefaultFont = ShapeDefaultFont;
            //A shape is rotated around its center: a group at the centre holds the rotation, and the paths are added to the group under it,
            //which moves them back by the same amount. The shape's bounds are fixed, so the centre is stored once.
            var shapeCenter = new Vector2(parentBounds.Width / 2, parentBounds.Height / 2);
            var shapeRotation = new GroupRenderItem(shapeGroup, shape.Rotation);
            shapeRotation.Name = "ShapeRotation";
            shapeRotation.LocalPosition = shapeCenter;
            var rotatedShape = new GroupRenderItem(shapeRotation);
            rotatedShape.Name = "ShapeRotationOffset";
            rotatedShape.LocalPosition = -shapeCenter;

            RenderItems.Add(shapeGroup);

            if (style==eShapeStyle.CustomShape)
            {
                foreach (var path in shape.CustomGeom.DrawingPaths)
                {
                    rotatedShape.ChildObjects.Add(AddFromPaths(Bounds, path));
                }
            }
            else
            {
                var shapeDef = PresetShapeDefinitions.ShapeDefinitions[(ShapeStyle)style].Clone();
                if (shape.HasCustomAdjustmentPoints())
                {
                    shapeDef.Calculate(shape._width, shape._height, shape.TextBody.TextAutofit == eTextAutofit.ShapeAutofit, shape.GetAdjustmentPointsNames().ToList(), shape.GetAdjustmentPointsList().ToList());
                }
                else
                {
                    shapeDef.Calculate(shape._width, shape._height, shape.TextBody.TextAutofit == eTextAutofit.ShapeAutofit, null, null);
                }

                //Draw Filled path's
                foreach (var path in shapeDef.ShapePaths)
                {
                    if (path.Fill != PathFillMode.None)
                    {
                        rotatedShape.ChildObjects.Add(AddFromPaths(parentBounds, path, true, false));
                    }
                }

                //Draw border path's
                foreach (var path in shapeDef.ShapePaths)
                {
                    if (path.Stroke)
                    {
                        rotatedShape.ChildObjects.Add(AddFromPaths(parentBounds, path, false, true));
                    }
                }

                if (shape.Text != null)
                {
                    if (shapeDef.TextBoxRect != null)
                    {
                        InsetTextBox = new RectRenderItem(Bounds);
                        InsetTextBox.Left = (float)shapeDef.TextBoxRect.LeftValue.PixelToPoint();
                        InsetTextBox.Top = (float)shapeDef.TextBoxRect.TopValue.PixelToPoint();
                        InsetTextBox.Style.FillOpacity = 0.3d;

                        if (shape.TextBody.TextAutofit != eTextAutofit.ShapeAutofit)
                        {
                            InsetTextBox.Width = ((double)((float)shapeDef.TextBoxRect.RightValue - (float)shapeDef.TextBoxRect.LeftValue)).PixelToPoint();
                            InsetTextBox.Height = ((double)((float)shapeDef.TextBoxRect.BottomValue - (float)shapeDef.TextBoxRect.TopValue)).PixelToPoint();
                        }
                        else
                        {
                            InsetTextBox.Width = (float)shapeDef.TextBoxRect.RightValue.PixelToPoint();
                            InsetTextBox.Height = (float)shapeDef.TextBoxRect.BottomValue.PixelToPoint();
                        }
                    }
                    else
                    {
                        InsetTextBox = null;
                    }


                    if (InsetTextBox != null)
                    {
                        InsetTextBox.Style.FillOpacity = 0.3d;
                    }

                    TextBody = CreateTextBodyItem(shape.TextBody);
                }
            }
        }

        protected RenderItem AddFromPaths(BoundingBox parent, DrawingPath path, bool drawFill = true, bool drawBorder = true)
        {
            var pi = new PathRenderItem(parent);
            var coordinates = new List<double>();
            PathCommand cmd = null;
            PathsBase pCmd = null;
            double cx = 0, cy = 0;
            foreach (var p in path.Paths)
            {
                switch (p.Type)
                {
                    case PathDrawingType.MoveTo:
                        AddCmd(pi, path, coordinates, ref cmd, pCmd, p, PathCommandType.Move);
                        break;
                    case PathDrawingType.LineTo:
                        AddCmd(pi, path, coordinates, ref cmd, pCmd, p, PathCommandType.Line);
                        break;
                    case PathDrawingType.CubicBezierTo:
                        AddCmd(pi, path, coordinates, ref cmd, pCmd, p, PathCommandType.CubicBézier);
                        break;
                    case PathDrawingType.QuadBezierTo:
                        AddCmd(pi, path, coordinates, ref cmd, pCmd, p, PathCommandType.QuadraticBézier);
                        break;
                    case PathDrawingType.ArcTo:
                        SetCmdCoordinats(cmd, p, coordinates);
                        AddArc(pi, path, coordinates, pCmd, out cx, out cy, p);
                        cmd = null;
                        break;
                    case PathDrawingType.Close:
                        if (pi.Commands[pi.Commands.Count - 1].Type != PathCommandType.Arc)
                        {
                            pi.Commands[pi.Commands.Count - 1].Coordinates = coordinates.ToArray();
                            coordinates.Clear();
                        }
                        pi.Commands.Add(new PathCommand(PathCommandType.End));
                        cmd = null;
                        break;
                }
                pCmd = p;
            }
            if (coordinates.Count > 0)
            {
                pi.Commands[pi.Commands.Count - 1].Coordinates = coordinates.ToArray();
            }
            var shape = (ExcelShape)Drawing;
            var shapeDefaultStyle = Theme.ObjectDefaults.ShapeDefinition.Style;
            var style = pi.Style;
            if (drawFill)
            {
                style.FillColorSource = path.Fill;
                style.SetDrawingPropertiesFill(Theme, shape.Fill, shape.ThemeStyles?.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, ColorConverter.GetThemeColor(Theme, shapeDefaultStyle.FillReference.ShapeColor));
                if (path.Fill != PathFillMode.None && shape.Effect != null)
                {
                    //The effects of the shape (inner and outer shadow, glow) are applied to the filled paths.
                    style.SetDrawingPropertiesEffects(Theme, shape.Effect);
                }
            }
            else
            {
                style.FillColorSource = PathFillMode.None;
                style.FillColor = "none";
            }

            if (drawBorder)
            {
                style.BorderColorSource = path.Stroke ? PathFillMode.Norm : PathFillMode.None;
                style.SetDrawingPropertiesBorder(Theme, shape.Border, shape.ThemeStyles?.BorderReference.Color, path.Stroke, ()=> ColorConverter.GetThemeColor(Theme, shapeDefaultStyle.BorderReference.ShapeColor), 0.75d);
            }
            else
            {
                style.BorderColorSource = PathFillMode.None;
                style.BorderColor = "none";
            }

            return pi;
        }
        public string ViewBox 
        { 
            get
            {
                double l=0, t=0, r=1, b=1;
                foreach(var item in RenderItems)
                {
                    if(item is RenderItem ri)
                    {
                        if(ri.GlobalLeft<l)
                        {
                            l = ri.GlobalLeft;
                        }
                        if(ri.GlobalTop<t)
                        {
                            t = ri.GlobalTop;
                        }
                        if(ri.GlobalRight > r)
                        {
                            r = ri.GlobalRight;
                        }
                        if(ri.GlobalBottom > b)
                        {
                            b = ri.GlobalBottom;
                        }
                    }
                }
                return $"{(Bounds.Left).PointToPixelString()},{Bounds.Top.PointToPixelString()},{Bounds.Right.PointToPixelString()},{Bounds.Bottom.PointToPixelString()}";
            }
        }
        DrawingTextBody CreateTextBodyItem(ExcelTextBody bodyOrig)
        {
            if (InsetTextBox == null)
            {
                GetShapeInnerBound(out double x, out double y, out double width, out double height);
                InsetTextBox = new RectRenderItem(Bounds);
                InsetTextBox.Left = x.PixelToPoint();
                InsetTextBox.Top = y.PixelToPoint();
                InsetTextBox.Width = width.PixelToPoint();
                InsetTextBox.Height = height.PixelToPoint();
                //InsetTextBox.Bounds.Parent = RenderTextbox.Parent; //TODO:Check that textBody is correct.
            }

            double l, r, t, b;
            bodyOrig.GetInsetsOrDefaults(out l, out t, out r, out b);

            MarginTextBox = new RectRenderItem(InsetTextBox);

            MarginTextBox.Top = t;
            MarginTextBox.Left = l;
            MarginTextBox.Width = InsetTextBox.Width - r - l;
            MarginTextBox.Height = InsetTextBox.Height - b - t;

            //The text is rotated with the shape, around the center of the shape: a group at the shape centre holds the rotation,
            //and the group under it moves back to the shape's origin. The inset group goes under that, so the inset is not part of the pivot.
            var shapeRotationAngle = Drawing is ExcelShape textShape ? textShape.Rotation : 0;
            BoundingBox insetParent = this.Bounds;
            //The outermost group of the text, added to the render items.
            GroupRenderItem textRoot = null;
            if (shapeRotationAngle != 0)
            {
                var shapeCenter = new Vector2(Bounds.Width / 2, Bounds.Height / 2);
                var textRotation = new GroupRenderItem(this.Bounds, shapeRotationAngle);
                textRotation.Name = "TextRotation";
                textRotation.LocalPosition = shapeCenter;
                var textRotationOffset = new GroupRenderItem(textRotation);
                textRotationOffset.Name = "TextRotationOffset";
                textRotationOffset.LocalPosition = -shapeCenter;
                insetParent = textRotationOffset;
                textRoot = textRotation;
            }

            var insetGrp = new GroupRenderItem(insetParent);
            insetGrp.Left = InsetTextBox.Left;
            insetGrp.Top = InsetTextBox.Top;
            insetGrp.Name = $"{Drawing.Name}_InsetTextBox_Pos";
            textRoot = textRoot ?? insetGrp;

            var marginGroup = new GroupRenderItem(insetGrp);
            marginGroup.Left = MarginTextBox.Left;
            marginGroup.Top = MarginTextBox.Top;
            marginGroup.Name = $"{Drawing.Name}_MarginTextbox_Pos";
            //insetGrp.AddChildItem(marginGroup);

            //grp.Bounds.Position = MarginTextBox.Bounds.Position;
            //grp.TranslationOffset = new Point(InsetTextBox.Left, InsetTextBox.Top);
            //grp.Bounds.Position = new EPPlus.Graphics.Geometry.Vector2(InsetTextBox.GlobalLeft, InsetTextBox.GlobalRight);
            //grp.AddChildItem(InsetTextBox);
            //grp.AddChildItem(MarginTextBox);
            //RenderItems.Add(insetGrp);

            //RenderItems.Add(InsetTextBox);
            //RenderItems.Add(MarginTextBox);

            MeasurementFont defaultFont = DefaultFonts2007Style.Shape;

            if(Drawing is ExcelShapeBase shapeBase)
            {
                if(shapeBase.HasFont)
                {
                    defaultFont = shapeBase.Font.GetMeasureFont(null);
                }
            }

            //Left and Top are already set by MarginTextBox we need not set them again
            var txtBodyItem = new DrawingTextBody(RenderContext, Drawing, MarginTextBox, defaultFont, 0, 0, MarginTextBox.Width, MarginTextBox.Height);
            txtBodyItem.Name = $"{Drawing.Name}_TxtBodyItem";
            txtBodyItem.ImportTextBodyAndParagraphs(bodyOrig);

            txtBodyItem.Parent = marginGroup;

            foreach (var paragraph in txtBodyItem.Paragraphs)
            {
                paragraph.Name = $"{Drawing.Name}_{paragraph.Name}";
            }
            //txtBodyItem.AppendRenderItems(marginGroup.ChildObjects);
            //txtBodyItem.Left += InsetTextBox.Left;
            //txtBodyItem.Top += InsetTextBox.Top;

            RenderItems.Add(textRoot);

            //ChartAreaRenderItems.Add(new SvgEndGroupItem(this, Bounds));

            return txtBodyItem;
        }

        //private void RenderText(StringBuilder sb)
        //{
        //    //RenderDebugTextBox(sb);
        //    textBody.Render(sb);
        //}

        //private void RenderDebugTextBox(StringBuilder sb)
        //{
        //    InsetTextBox.FillOpacity = 0.3d;
        //    InsetTextBox.FillColor = "green";
        //    InsetTextBox.Render(sb);

        //    MarginTextBox.FillColor = "red";
        //    MarginTextBox.FillOpacity = 0.3;
        //    MarginTextBox.Render(sb);
        //    //InsetTextBox.GetBounds(out double l, out double t, out double r, out double b);

        //    //var area = textBody.Bounds;

        //    ////Temporarily set as child bounds
        //    //insetTextBox.Bounds.Left = (float)area.Left + l;
        //    //insetTextBox.Bounds.Top = (float)area.Top + t;
        //    //insetTextBox.Bounds.Width = (float)area.Width;
        //    //insetTextBox.Bounds.Height = (float)area.Height;

        //    //insetTextBox.FillColor = "blue";

        //    ////Render the inner area
        //    //insetTextBox.Render(sb);

        //    ////Reset variables so that the rendering of children later aren't affected
        //    //insetTextBox.Bounds.Left = l;
        //    //insetTextBox.Bounds.Top = t;
        //    //insetTextBox.Bounds.Right = r;
        //    //insetTextBox.Bounds.Bottom = b;
        //}

        private void GetShapeInnerBound(out double x, out double y, out double width, out double height)
        {
            double currentX = 0, currentY = 0, xe, ye;
            x = y = 0;
            width = xe = Bounds.Width;
            height = ye = Bounds.Height;
            foreach (var item in RenderItems)
            {
                if (item is RenderItem ri)
                {
                    switch (ri.Type)
                    {
                        case RenderItemType.Rect:
                            var rectItem = (RectRenderItem)ri;
                            x = rectItem.Left;
                            y = rectItem.Top;
                            width = rectItem.Width;
                            height = rectItem.Height;
                            break;
                        case RenderItemType.Path:
                            var pathItem = (PathRenderItem)ri;
                            foreach (var cmd in pathItem.Commands)
                            {
                                var cmdCoordinates = new List<Coordinate>();
                                for (int i = 0; i < cmd.Coordinates.Length; i++)
                                {
                                    switch (cmd.Type)
                                    {
                                        case PathCommandType.Move:
                                            if (i == 0)
                                            {
                                                currentX = cmd.Coordinates[i];
                                                currentY = cmd.Coordinates[++i];
                                            }
                                            else
                                            {
                                                HandleLine(ref currentX, ref currentY, ref xe, ref ye, cmd, cmdCoordinates, ref i);
                                            }
                                            break;
                                        case PathCommandType.VerticalLine:
                                            HandleVertical(y, ref currentY, ref xe, cmd.Coordinates[i]);
                                            break;
                                        case PathCommandType.HorizontalLine:
                                            HandleHorizontal(x, ref currentX, ref xe, cmd.Coordinates[i]);
                                            break;
                                        case PathCommandType.Line:
                                            HandleLine(ref currentX, ref currentY, ref xe, ref ye, cmd, cmdCoordinates, ref i);
                                            break;
                                        case PathCommandType.CubicBézier:
                                            if (currentX > x)
                                            {
                                                x = currentX;
                                            }
                                            if (currentY > y)
                                            {
                                                y = currentY;
                                            }
                                            i += 4;
                                            break;

                                    }
                                }
                            }
                            break;
                    }
                }
                if (xe != double.MinValue)
                {
                    width = xe - x;
                }
                if (ye != double.MinValue)
                {
                    height = ye - y;
                }
            }
        }

        private static void HandleLine(ref double currentX, ref double currentY, ref double xe, ref double ye, PathCommand cmd, List<Coordinate> cmdCoordinates, ref int i)
        {
            xe = cmd.Coordinates[i];
            ye = cmd.Coordinates[++i];
            if (xe == currentX || ye == currentY)
            {
                if (cmdCoordinates.Count == 0)
                {
                    cmdCoordinates.Add(new Coordinate(currentX, currentY));
                }
                cmdCoordinates.Add(new Coordinate(xe, ye));
            }
            else
            {
                var w = Math.Abs(xe - currentX);
                var h = Math.Abs(ye - currentY);
                cmdCoordinates.Add(new Coordinate((Math.Min(xe, currentX) + w) / 2, (Math.Min(ye, currentY) + h) / 2));
            }
            currentX = xe;
            currentY = ye;
        }


        private static void HandleVertical(double y, ref double currentY, ref double ye, double yec)
        {
            if (currentY < y || currentY == double.MinValue)
            {
                currentY = y;
            }
            if (ye > yec || ye == double.MinValue)
            {
                ye = yec;
            }
        }
        private static void HandleHorizontal(double x, ref double currentX, ref double xe, double xec)
        {
            if (currentX < x || currentX == double.MinValue)
            {
                currentX = x;
            }
            if (xe > xec || xe == double.MinValue)
            {
                xe = xec;
            }
        }
        protected static void AddCmd(PathRenderItem pi, DrawingPath path, List<double> coordinates, ref PathCommand cmd, PathsBase pp, PathsBase p, PathCommandType commandType)
        {
            if (pp == null || pp.Type != p.Type)
            {
                SetCmdCoordinats(cmd, p, coordinates);
                cmd = new PathCommand(commandType);
                pi.Commands.Add(cmd);
            }
            AddToCoordinates(path, coordinates, p);
        }
        protected static void AddArc(PathRenderItem pi, DrawingPath path, List<double> coordinates, PathsBase pCmd, out double startPointX, out double startPointY, PathsBase p)
        {
            //var width = ((double)path.Width.Value / ExcelDrawing.EMU_PER_PIXEL);
            //var height = ((double)path.Height.Value / ExcelDrawing.EMU_PER_PIXEL);
            var arc = (ArcTo)p;
            PathCommand c = null;
            startPointX = pCmd.EndX;
            startPointY = pCmd.EndY;
            if (startPointX != 0) startPointX /= ExcelDrawing.EMU_PER_POINT;
            if (startPointY != 0) startPointY /= ExcelDrawing.EMU_PER_POINT;
            var wR = arc.WidthRadius.Value / ExcelDrawing.EMU_PER_POINT;
            var hR = arc.HeightRadius.Value / ExcelDrawing.EMU_PER_POINT;
            if (wR == 0 && hR == 0)
            {
                return;
            }
            var stA = arc.StartAngle.Value / 60000d;
            var swA = arc.SwingAngle.Value / 60000d;

            while (swA != 0)
            {
                var aAdd = swA < 0 ? Math.Max(swA, -180) : Math.Min(swA, 180);
                var endAngle = AngleToRadians(stA + aAdd);

                var stA_Adj = stA < 0 ? (stA + 360) % 360 : stA;
                var adjRads = AngleToRadians(stA_Adj);

                //Start and End angles are NOT the 't' angle of the equations we use.
                //The angles we are given are DIRECTLY against the ellipse. Or point 'P' in a parametric form
                //Therefore we have to use the angle we have to calculate the angles needed for our formulas.
                var angleT = Math.Atan((wR * Math.Tan(adjRads)) / hR);
                var angleTEnd = Math.Atan((wR * Math.Tan(endAngle)) / hR);

                //Atan can only return values on positive x 90° to -90°
                //So we must adjust by adding Pi (180°) if x of the angle is negative
                if (Math.Cos(adjRads) < 0)
                {
                    angleT += (Math.Round((double)System.Math.PI, 14));
                }
                if (Math.Cos(endAngle) < 0)
                {
                    angleTEnd += (Math.Round((double)System.Math.PI, 14));
                }

                var centerX = startPointX - (wR * Math.Cos(angleT));
                var centerY = startPointY - (hR * Math.Sin(angleT));
                var endX = (double)centerX + (wR * Math.Cos(angleTEnd));
                var endY = (double)centerY + (hR * Math.Sin(angleTEnd));
                c = new PathCommand(PathCommandType.Arc, wR, hR, 0, 0, swA < 0 ? 0 : 1, endX, endY);
                pi.Commands.Add(c);
                stA += aAdd;
                swA -= aAdd;
                if (wR != 0)
                {
                    startPointX = endX;
                }
                if (hR != 0)
                {
                    startPointY = endY;
                }
                ((ArcTo)p).SetEndCoordinates(endX * ExcelDrawing.EMU_PER_POINT, endY * ExcelDrawing.EMU_PER_POINT);
            }
        }

        protected static double AngleToRadians(double angle)
        {
            return MConverter.DegreesToRadians(angle);
        }
        protected static void SetCmdCoordinats(PathCommand cmd, PathsBase p, List<double> coordinates)
        {
            if (cmd != null)
            {
                cmd.Coordinates = coordinates.ToArray();
                if (cmd.Coordinates.Length > 0)
                {
                    coordinates.Clear();
                }
            }
        }
        private static void AddToCoordinates(DrawingPath path, List<double> coordinates, PathsBase p)
        {
            var mt = (PathWithCoordinates)p;
            foreach (var c in mt.Coordinates)
            {
                coordinates.Add(c.X.Value / ExcelDrawing.EMU_PER_POINT);
                coordinates.Add(c.Y.Value / ExcelDrawing.EMU_PER_POINT);
            }
        }
    }
}