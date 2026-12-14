/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/27/2020         EPPlus Software AB       Initial release EPPlus 5
 *************************************************************************************************/
using OfficeOpenXml.Drawing.Style.Coloring;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.Utils.EnumUtils;
using System;
using System.Xml;

namespace OfficeOpenXml.Drawing.Style.Fill
{
    /// <summary>
    /// A gradient fill. This fill gradual transition from one color to the next.
    /// </summary>s
    public class ExcelDrawingGradientFill : ExcelDrawingFillBase
    {
        private string[] _schemaNodeOrder;
        internal ExcelDrawingGradientFill(XmlNamespaceManager nsm, XmlNode topNode, string[]  schemaNodeOrder, Action initXml) : base(nsm, topNode,"", initXml)
        {
            _schemaNodeOrder = schemaNodeOrder;
            GetXml();
            //A gradFill read from the package keeps its xml untouched on save unless a property is changed.
            //A new (empty) gradFill node is always written.
            if (topNode != null && (topNode.HasChildNodes || (topNode.Attributes != null && topNode.Attributes.Count > 0)))
            {
                _loadedState = GetState();
            }
        }

        string _loadedState = null;
        private string GetState()
        {
            var ci = System.Globalization.CultureInfo.InvariantCulture;
            var sb = new System.Text.StringBuilder();
            sb.Append(RotateWithShape).Append('|').Append(TileFlip).Append('|').Append(ShadePath);
            if (LinearSettings != null)
            {
                sb.Append("|lin:").Append(LinearSettings.Angle.ToString("R", ci)).Append(',').Append(LinearSettings.Scaled);
            }
            AppendRect(sb, "|fp:", FocusPoint, ci);
            AppendRect(sb, "|tr:", TileRectangle, ci);
            return sb.ToString();
        }
        private static void AppendRect(System.Text.StringBuilder sb, string prefix, ExcelDrawingRectangle r, IFormatProvider ci)
        {
            if (r == null) return;
            sb.Append(prefix)
              .Append(r.TopOffset.ToString("R", ci)).Append(',')
              .Append(r.BottomOffset.ToString("R", ci)).Append(',')
              .Append(r.LeftOffset.ToString("R", ci)).Append(',')
              .Append(r.RightOffset.ToString("R", ci));
        }

        /// <summary>
        /// The direction(s) in which to flip the gradient while tiling
        /// </summary>
        public eTileFlipMode TileFlip { get; set; }
        /// <summary>
        /// If the fill rotates along with shape.
        /// </summary>
        public bool RotateWithShape
        {
            get;
            set;
        }
        ExcelDrawingGradientFillColorList _colors = null;
        const string ColorsPath = "a:gsLst";
        /// <summary>
        /// A list of colors and their positions in percent used to generate the gradiant fill
        /// </summary>
        public ExcelDrawingGradientFillColorList Colors
        {
            get
            {
                if (_colors == null)
                {
                    _colors = new ExcelDrawingGradientFillColorList(_nsm, _topNode, ColorsPath, _schemaNodeOrder);
                }
                return _colors;
            }
        }
        /// <summary>
        /// The fill style. 
        /// </summary>
        public override eFillStyle Style
        {
            get
            {
                return eFillStyle.GradientFill;
            }
        }

        internal override string NodeName
        {
            get
            {
                return "a:gradFill";
            }
        }

        internal override void SetXml(XmlNamespaceManager nsm, XmlNode node)
        {
            _initXml?.Invoke();
            if (_xml == null) InitXml(nsm, node,"");
            CheckTypeChange(NodeName);
            _xml.SetXmlNodeBool("@rotWithShape", RotateWithShape);
            if (TileFlip == eTileFlipMode.None)
            {
                _xml.DeleteNode("@flip");
            }
            else
            {
                _xml.SetXmlNodeString("@flip", TileFlip.ToString().ToLower());
            }

            //CT_GradientFillProperties: gsLst, then lin or path (a choice), then tileRect.
            _xml.SchemaNodeOrder = new string[] { "gsLst", "lin", "path", "tileRect" };
            if (ShadePath == eShadePath.Linear)
            {
                _xml.DeleteNode("a:path");
                //Keep a:lin when it exists, so a change to angle 0 or to scaled is written. Otherwise only write non-default values.
                if (LinearSettings != null && (LinearSettings.Angle != 0 || LinearSettings.Scaled || _xml.ExistsNode("a:lin")))
                {
                    _xml.SetXmlNodeAngle("a:lin/@ang", LinearSettings.Angle);
                    _xml.SetXmlNodeBool("a:lin/@scaled", LinearSettings.Scaled);
                }
            }
            else
            {
                _xml.DeleteNode("a:lin");
                _xml.SetXmlNodeString("a:path/@path", GetPathString(ShadePath));
                _xml.SetXmlNodePercentage("a:path/a:fillToRect/@b", FocusPoint.BottomOffset, true, int.MaxValue/10000);
                _xml.SetXmlNodePercentage("a:path/a:fillToRect/@t", FocusPoint.TopOffset, true, int.MaxValue / 10000);
                _xml.SetXmlNodePercentage("a:path/a:fillToRect/@l", FocusPoint.LeftOffset, true, int.MaxValue / 10000);
                _xml.SetXmlNodePercentage("a:path/a:fillToRect/@r", FocusPoint.RightOffset, true, int.MaxValue / 10000);
            }

            //tileRect is a child of gradFill, not of path, and applies to both linear and path gradients.
            //An all-zero rectangle is the default, so it is only written when it exists or has been given a value.
            _xml.DeleteNode("a:path/a:tileRect");   //Remove the misplaced node written by earlier versions.
            if (TileRectangle != null &&
                (_xml.ExistsNode("a:tileRect") || TileRectangle.TopOffset != 0 || TileRectangle.BottomOffset != 0 || TileRectangle.LeftOffset != 0 || TileRectangle.RightOffset != 0))
            {
                _xml.SetXmlNodePercentage("a:tileRect/@b", TileRectangle.BottomOffset, true, int.MaxValue / 10000);
                _xml.SetXmlNodePercentage("a:tileRect/@t", TileRectangle.TopOffset, true, int.MaxValue / 10000);
                _xml.SetXmlNodePercentage("a:tileRect/@l", TileRectangle.LeftOffset, true, int.MaxValue / 10000);
                _xml.SetXmlNodePercentage("a:tileRect/@r", TileRectangle.RightOffset, true, int.MaxValue / 10000);
            }
        }

        private string GetPathString(eShadePath shadePath)
        {
            switch(shadePath)
            {
                case eShadePath.Circle:
                    return "circle";
                case eShadePath.Rectangle:
                    return "rect";
                case eShadePath.Shape:
                    return "shape";
                default:
                    throw (new ArgumentException("Unhandled ShadePath"));
            }
        }

        internal override void GetXml()
        {
            _colors = new ExcelDrawingGradientFillColorList(_xml.NameSpaceManager, _xml.TopNode, ColorsPath, _schemaNodeOrder);
            RotateWithShape = _xml.GetXmlNodeBool("@rotWithShape");
            try
            {
                var s = _xml.GetXmlNodeString("@flip");
                if (string.IsNullOrEmpty(s))
                {
                    TileFlip = eTileFlipMode.None;
                }
                else
                {
                    TileFlip = (eTileFlipMode)Enum.Parse(typeof(eTileFlipMode), s, true);
                }
            }
            catch
            {
                TileFlip = eTileFlipMode.None;
            }

            var cols = _xml.TopNode.SelectSingleNode("a:gsLst", _xml.NameSpaceManager);
            if (cols != null)
            {
                foreach (XmlNode c in cols.ChildNodes)
                {
                    if (c.NodeType == XmlNodeType.Element)
                    {
                        var xml = XmlHelperFactory.Create(_xml.NameSpaceManager, c);
                        _colors.Add(xml.GetXmlNodeDouble("@pos") / 1000, c);
                    }
                }
            }
            var path=_xml.GetXmlNodeString("a:path/@path");
            if(!string.IsNullOrEmpty(path))
            {
                if (path == "rect") path = "rectangle";
                ShadePath = path.ToEnum(eShadePath.Linear);
            }
            else
            {
                ShadePath = eShadePath.Linear;
            }
            if(ShadePath==eShadePath.Linear)
            {
                LinearSettings = new ExcelDrawingGradientFillLinearSettings(_xml);
            }
            else
            {
                FocusPoint = new ExcelDrawingRectangle(_xml, "a:path/a:fillToRect/", 0);
            }
            //tileRect is a child of gradFill for both linear and path gradients.
            TileRectangle = new ExcelDrawingRectangle(_xml, "a:tileRect/", 0);
        }
        eShadePath _shadePath = eShadePath.Linear;
        /// <summary>
        /// Specifies the shape of the path to follow
        /// </summary>
        public eShadePath ShadePath
        {
            get
            {
                return _shadePath;
            }
            set
            {
                if(value==eShadePath.Linear)
                {
                    LinearSettings = new ExcelDrawingGradientFillLinearSettings();
                    FocusPoint = null;
                }
                else
                {
                    LinearSettings = null;
                    FocusPoint = new ExcelDrawingRectangle(50);
                }
                _shadePath = value;
            }
        }

        /// <summary>
        /// The focuspoint when ShadePath is set to a non linear value.
        /// This property is set to null if ShadePath is set to Linear
        /// </summary>
        public ExcelDrawingRectangle FocusPoint
        {
            get;
            private set;
        }
        /// <summary>
        /// The tile rectangle when ShadePath is set to a non linear value.
        /// This property is set to null if ShadePath is set to Linear
        /// </summary>
        public ExcelDrawingRectangle TileRectangle
        {
            get;
            private set;
        }
        /// <summary>
        /// Linear gradient settings.
        /// This property is set to null if ShadePath is set to Linear
        /// </summary>
        public ExcelDrawingGradientFillLinearSettings LinearSettings
        {
            get;
            private set;
        }
        internal override void UpdateXml()
        {
            //Nothing changed since the fill was read, so leave the xml as it is.
            if (_loadedState != null && _xml != null && _loadedState == GetState()) return;

            if (_xml == null) CreateXmlHelper();
            SetXml(_nsm, _xml.TopNode);
        }
    }
}
