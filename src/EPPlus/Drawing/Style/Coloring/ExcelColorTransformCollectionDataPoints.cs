using OfficeOpenXml.Drawing.Theme;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OfficeOpenXml.Utils.TypeConversion;

namespace OfficeOpenXml.Drawing.Style.Coloring
{
    internal class ExcelColorTransformCollectionDataPoints
    {
        ExcelColorTransformCollection _pattern1;
        ExcelColorTransformCollection _pattern2;
        ExcelColorTransformCollection _pattern3;
        ExcelColorTransformCollection _pattern4;

        int[] _pattern1Tints = new[] {88, 55, 78, 92, 70, 30 };
        int[] _pattern4Tints = new[] {5, 55, 78, 15, 70, 30 };



        internal ExcelColorTransformCollectionDataPoints()
        {
            _pattern1 = new ExcelColorTransformCollection();
            _pattern1.AddTint(88);
            _pattern1.AddTint(55);
            _pattern1.AddTint(78);
            _pattern1.AddTint(92);
            _pattern1.AddTint(70);
            _pattern1.AddTint(30);

            //Accent 1, 2, 3 etc. No change
            _pattern2 = new ExcelColorTransformCollection();

            _pattern3 = new ExcelColorTransformCollection();
            _pattern3.AddShade(50);
            _pattern3.AddShade(50);
            _pattern3.AddShade(50);
            _pattern3.AddShade(50);
            _pattern3.AddShade(50);
            _pattern3.AddShade(50);

            _pattern4 = new ExcelColorTransformCollection();
            _pattern4.AddTint(5);
            _pattern4.AddTint(55);
            _pattern4.AddTint(78);
            _pattern4.AddTint(15);
            _pattern4.AddTint(70);
            _pattern4.AddTint(30);
        }

        internal ExcelColorTransformCollection GetCollection(int patternIndex)
        {
            switch (patternIndex)
            {
                case 1: return _pattern1;
                case 2: return _pattern2;
                case 3: return _pattern3;
                case 4: return _pattern4;
                default: return null;
            }
        }

        internal System.Drawing.Color? GetColor(System.Drawing.Color baseColor, int patternIndex, int datapointIndex)
        {
            switch (patternIndex)
            {
                case 1: return ColorConverter.ApplyTintDrawing(baseColor, _pattern1Tints[datapointIndex]);
                case 3: return ColorConverter.ApplyTintDrawing(baseColor, -0.5d);
                case 4: return ColorConverter.ApplyTintDrawing(baseColor, _pattern4Tints[datapointIndex]);
                default: return baseColor;
            }
            //var collection = GetCollection(patternIndex);
            //ColorConverter.applyt
            //collection[datapointIndex]
        }
    }
}
