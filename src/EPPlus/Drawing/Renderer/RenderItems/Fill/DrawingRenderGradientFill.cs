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
using EPPlus.Export.ImageRenderer.RenderItems;
using EPPlus.Export.Utils;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Style.Fill;
using OfficeOpenXml.Drawing.Theme;
using System;
using System.Collections.Generic;
using System.Drawing;
using EPPlusColorConverter = OfficeOpenXml.Utils.TypeConversion.ColorConverter;

namespace EPPlus.DrawingRenderer.RenderItems
{
    internal class DrawingRenderGradientFill : RenderGradientFill
    {
        public DrawingRenderGradientFill(ExcelTheme theme, ExcelDrawingGradientFill gradientFill, UserSpaceSettings userSpaceOnUse, Color? placeholderColor = null) : base()
        {
            //this.Settings = gradientFill;
            for (int i = 0; i < gradientFill.Colors.Count; i++)
            {
                var cm = gradientFill.Colors[i].Color;
                var opacity = EPPlusColorConverter.GetOpacity(cm);
                Color color;
                if (placeholderColor.HasValue && cm.ColorType == eDrawingColorType.Scheme && cm.SchemeColor.Color == eSchemeColor.Style)
                {
                    //phClr in a theme style is replaced by the color of the item using the style.
                    color = EPPlusColorConverter.ApplyTransforms(placeholderColor.Value, cm.Transforms);
                }
                else
                {
                    color = EPPlusColorConverter.GetThemeColor(theme, cm);
                }
                var c = new GradientFillColor(gradientFill.Colors[i].Position, color);
                c.Opacity = opacity;
                Colors.Add(c);
            }

            //Node is empty. Add excel's hardcoded default
            if (gradientFill._topNode.HasChildNodes == false)
            {
                var c = new GradientFillColor(0, Color.Black);
                c.Opacity = 1;
                var c2 = new GradientFillColor(100, Color.White);
                c2.Opacity = 1;
                Colors.Add(c);
                Colors.Add(c2);
            }

            if (gradientFill.FocusPoint != null)
            {
                FocusPoint = gradientFill.FocusPoint.AsOffsetRectangle();
            }

            if (gradientFill.TileRectangle != null)
            {
                TileRectangle = gradientFill.TileRectangle.AsOffsetRectangle();
            }

            ShadePath = (ShadePath)gradientFill.ShadePath;
            
            if (gradientFill.LinearSettings != null)
            {
                LinearSettings.Angle = gradientFill.LinearSettings.Angle;
                LinearSettings.Scaled = gradientFill.LinearSettings.Scaled;
            }
            UserSpaceOnUse = userSpaceOnUse;
        }
    }
}