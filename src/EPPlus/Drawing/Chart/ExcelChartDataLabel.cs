/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  04/24/2020         EPPlus Software AB       Initial release EPPlus 5
 *************************************************************************************************/
using System.Collections.Generic;
using System.Xml;
using OfficeOpenXml.Drawing.Interfaces;
using OfficeOpenXml.Drawing.Style.Effect;
using OfficeOpenXml.Drawing.Style.ThreeD;
using OfficeOpenXml.Style;

namespace OfficeOpenXml.Drawing.Chart
{
    /// <summary>
    /// Data labels on the chart level. 
    /// This class is inherited by ExcelChartSerieDataLabel
    /// </summary>
    public abstract class ExcelChartDataLabel : XmlHelper, IDrawingStyle
    {
        internal ExcelChart _chart;
        internal string _nodeName;
        internal string NsPrefix { private set; get; }
        private readonly string _formatPath;
        private readonly string _sourceLinkedPath;
        private string _richTextPath = "";
        private string _defTxBodyPath = "";

        private string fontPropertiesPath = "";

        internal bool HasDeleteNode => GetXmlNodeBool($"{NsPrefix}:delete");

        internal ExcelChartDataLabel(ExcelChart chart, XmlNamespaceManager ns, XmlNode node, string nodeName, string nsPrefix)
           : base(ns,node)
       {
            _nodeName = nodeName;
            _chart = chart;
            NsPrefix = nsPrefix;
            _formatPath = $"{NsPrefix}:numFmt/@formatCode";
            _sourceLinkedPath = $"{NsPrefix}:numFmt/@sourceLinked";
            _defTxBodyPath = $"{NsPrefix}:txPr/a:bodyPr";
            _richTextPath = $"{NsPrefix}:tx/{NsPrefix}:rich";
            fontPropertiesPath = $"{NsPrefix}:txPr";
        }
        #region "Public properties"
        /// <summary>
        /// The position of the data labels
        /// </summary>
        public abstract eLabelPosition Position { get; set; }
       /// <summary>
       /// Show the values 
       /// </summary>
        public abstract bool ShowValue
        {
            get;
            set;
        }
       /// <summary>
       /// Show category names  
       /// </summary>
        public abstract bool ShowCategory
        {
            get;
            set;
        }
       /// <summary>
       /// Show series names
       /// </summary>
        public abstract bool ShowSeriesName
        {
            get;
            set;
        }
       /// <summary>
       /// Show percent values
       /// </summary>
        public abstract bool ShowPercent
        {
            get;
            set;
        }
       /// <summary>
       /// Show the leader lines
       /// </summary>
        public abstract bool ShowLeaderLines
        {
           get;
           set;
       }
       /// <summary>
       /// Show Bubble FontSize
       /// </summary>
       public abstract bool ShowBubbleSize
       {
            get;
            set;
       }
        /// <summary>
        /// Show the Lengend Key
        /// </summary>
        public abstract bool ShowLegendKey
        {
            get;
            set;
       }
       /// <summary>
       /// Separator string 
       /// </summary>
        public abstract string Separator
       {
            get;
            set;
       }

        /// <summary>
        /// The Numberformat string.
        /// </summary>
        public string Format
        {
            get
            {
                return GetXmlNodeString(_formatPath);
            }
            set
            {
                SetXmlNodeString(_formatPath, value);
                if (string.IsNullOrEmpty(value))
                {
                    SourceLinked = true;
                }
                else
                {
                    SourceLinked = false;
                }
            }
        }
        /// <summary>
        /// The Numberformats are linked to the source data.
        /// </summary>
        public bool SourceLinked
        {
            get
            {
                return GetXmlNodeBool(_sourceLinkedPath);
            }
            set
            {
                SetXmlNodeBool(_sourceLinkedPath, value);
            }
        }


        ExcelDrawingFill _fill = null;
       /// <summary>
       /// Access fill properties
       /// </summary>
       public ExcelDrawingFill Fill
       {
           get
           {
               if (_fill == null)
               {
                   _fill = new ExcelDrawingFill(_chart, NameSpaceManager, TopNode, $"{NsPrefix}:spPr", SchemaNodeOrder);
               }
               return _fill;
           }
       }
       ExcelDrawingBorder _border = null;
       /// <summary>
       /// Access border properties
       /// </summary>
       public ExcelDrawingBorder Border
       {
           get
           {
               if (_border == null)
               {
                   _border = new ExcelDrawingBorder(_chart, NameSpaceManager, TopNode, $"{NsPrefix}:spPr/a:ln", SchemaNodeOrder);
               }
               return _border;
           }
       }
        ExcelDrawingEffectStyle _effect = null;
        /// <summary>
        /// Effects
        /// </summary>
        public ExcelDrawingEffectStyle Effect
        {
            get
            {
                if (_effect == null)
                {
                    _effect = new ExcelDrawingEffectStyle(_chart, NameSpaceManager, TopNode, $"{NsPrefix}:spPr/a:effectLst", SchemaNodeOrder);
                }
                return _effect;
            }
        }
        ExcelDrawing3D _threeD = null;
        /// <summary>
        /// 3D properties
        /// </summary>
        public ExcelDrawing3D ThreeD
        {
            get
            {
                if (_threeD == null)
                {
                    _threeD = new ExcelDrawing3D(NameSpaceManager, TopNode, $"{NsPrefix}:spPr", SchemaNodeOrder);
                }
                return _threeD;
            }
        }

        ExcelTextFont _font = null;
       /// <summary>
       /// Access font properties
       /// </summary>
       public ExcelTextFont Font
       {
           get
           {
               if (_font == null)
               {
                   _font = new ExcelTextFontXml(_chart, NameSpaceManager, TopNode, $"{fontPropertiesPath}/a:p/a:pPr/a:defRPr", SchemaNodeOrder, CreateDefaultText);
               }
               return _font;
           }
       }
		ExcelDrawingTextSettings _textSettings = null;
		/// <summary>
		/// Text settings like fills, text outlines and effects 
		/// </summary>
		public ExcelDrawingTextSettings TextSettings
		{
			get
			{
				if (_textSettings == null)
				{
					_textSettings = new ExcelDrawingTextSettings(_chart, NameSpaceManager, TopNode, $"{NsPrefix}:txPr/a:p/a:pPr/a:defRPr", SchemaNodeOrder);
				}
				return _textSettings;
			}
		}
		void IDrawingStyleBase.CreatespPr()
        {
            CreatespPrNode();
        }

        private void CreateDefaultText()
        {
            if (TopNode.SelectSingleNode($"{NsPrefix}:txPr", NameSpaceManager) == null)
            {
                if (!ExistsNode($"{NsPrefix}:spPr"))
                {
                    var spNode = CreateNode($"{NsPrefix}:spPr");
                    spNode.InnerXml = "<a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/>";
                }
                var node = CreateNode($"{NsPrefix}:txPr");
                node.InnerXml = "<a:bodyPr anchorCtr=\"1\" anchor=\"ctr\" bIns=\"19050\" rIns=\"38100\" tIns=\"19050\" lIns=\"38100\" wrap=\"square\" vert=\"horz\" vertOverflow=\"ellipsis\" spcFirstLastPara=\"1\" rot=\"0\"><a:spAutoFit/></a:bodyPr><a:lstStyle/>";
            }
            
        }

        ExcelTextBody _defaultTextBody = null;
        ExcelTextBody _textBody = null;

        /// <summary>
        /// Access to text body properties
        /// </summary>
        public ExcelTextBody TextBody
        {
            get
            {
                if (_textBody == null)
                {
                    var txPrPath = $"{NsPrefix}:txPr";

                    _defaultTextBody = new ExcelTextBody(_chart, NameSpaceManager, TopNode, _defTxBodyPath, SchemaNodeOrder, ((ExcelTextFontXml)Font).CreateTopNode);
                    _defaultTextBody.defaultAlignment = eTextAlignment.Center;
                    var firstDefaultRunProperties = _defaultTextBody.Paragraphs.CreateOrGetDefaultRunProperties($"{txPrPath}/a:p/a:pPr/a:defRPr", TopNode);

                    if (ExistsNode($"{_richTextPath}/a:bodyPr"))
                    {
                        _textBody = new ExcelTextBody(_chart, NameSpaceManager, TopNode, $"{_richTextPath}/a:bodyPr", SchemaNodeOrder);
                        _textBody.defaultAlignment = eTextAlignment.Center;
                    }
                    else
                    {
                        _textBody = _defaultTextBody;
                    }

                    //Set property without updating xml
                    _textBody.Paragraphs.FirstDefaultRunProperties = _defaultTextBody.Paragraphs.FirstDefaultRunProperties;
                }
                return _textBody;
            }
        }

        internal bool HasNoText 
        { 
            get 
            { 
                if(HasDeleteNode == false)
                {
                    if(LinkedCell == null)
                    {
                        if(_textBody.HasParagraphs == false)
                        {
                            return true;
                        }
                        else
                        {
                            if (_textBody.Paragraphs.Count == 0)
                            {
                                return true;
                            }
                            else
                            {
                                if (_textBody.Paragraphs[0].HasTextRuns == false)
                                {
                                    return true;
                                }
                                else
                                {
                                    if (_textBody.Paragraphs[0].TextRuns.Count == 0)
                                    {
                                        return true;
                                    }
                                }
                            }
                        }
                    }
                }

                return false;

                //return HasDeleteNode == false && LinkedCell == null && _textBody == null && _textBody.HasParagraphs == false && _textBody.Paragraphs.Count != 0 && _textBody.Paragraphs[0].HasTextRuns == false && _textBody.Paragraphs[0].TextRuns.Count != 0; 
            } 
        }

        /// <summary>
        /// The pure text string in this datalabel
        /// Source could be either TextBody or LinkedCell
        /// If the datalabel has a Delete node returns string.Empty
        /// </summary>
        public string Text
        {
            get
            {
                if(HasDeleteNode)
                {
                    return string.Empty;
                }

                if (LinkedCell == null)
                {
                    
                    if(_textBody == null || _textBody.Paragraphs.Count <= 0 || _textBody.Paragraphs[0].TextRuns.Count <= 0)
                    {
                        return string.Empty;
                    }
                    return _textBody.Paragraphs.Text;
                }
                else
                {
                    if (LinkedCell.IsSingleCell == false)
                    {
                        string combinedString = "";
                        string separator = " ";
                        foreach (var address in LinkedCell)
                        {
                            combinedString += address.Text + separator;
                        }
                        return combinedString;
                    }
                    return LinkedCell.Text;
                }
            }
        }

        public ExcelRangeBase LinkedCell
        {
            get
            {
                var a = GetXmlNodeString($"{NsPrefix}:tx/{NsPrefix}:strRef/c:f");
                if (ExcelCellBase.IsValidAddress(a))
                {
                    var address = new ExcelAddressBase(a);
                    ExcelWorksheet ws;
                    if (string.IsNullOrEmpty(address.WorkSheetName))
                    {
                        ws = _chart.WorkSheet;
                    }
                    else
                    {
                        ws = _chart.WorkSheet.Workbook.Worksheets[address.WorkSheetName];
                    }
                    if (ws == null) return null;
                    return ws.Cells[address.LocalAddress];
                }
                return null;
            }
            set
            {
                if (value == null)
                {
                    DeleteNode($"{NsPrefix}:tx/{NsPrefix}:strRef");
                    DeleteNode($"{NsPrefix}:txPr");
                    fontPropertiesPath = $"{NsPrefix}:tx/{NsPrefix}:rich";
                }
                else
                {
                    DeleteNode($"{NsPrefix}:tx/{NsPrefix}:rich");
                    SetXmlNodeString($"{NsPrefix}:tx/{NsPrefix}:strRef/c:f", value.FullAddressAbsolute);
                    var cache = CreateNode($"{NsPrefix}:tx/{NsPrefix}:strRef/c:strCache", false, true);
                    cache.InnerXml = $"<c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{value.Text}</c:v></c:pt>";
                    fontPropertiesPath = $"{NsPrefix}:txPr";
                }
                _font = null;
            }
        }

        #endregion
        #region "Position Enum Translation"
        /// <summary>
        /// Translates the label position
        /// </summary>
        /// <param name="pos">The position enum</param>
        /// <returns>The string</returns>
        internal protected string GetPosText(eLabelPosition pos)
       {
           switch (pos)
           {
               case eLabelPosition.Bottom:
                   return "b";
               case eLabelPosition.Center:
                   return "ctr";
               case eLabelPosition.InBase:
                   return "inBase";
               case eLabelPosition.InEnd:
                   return "inEnd";
               case eLabelPosition.Left:
                   return "l";
               case eLabelPosition.Right:
                   return "r";
               case eLabelPosition.Top:
                   return "t";
               case eLabelPosition.OutEnd:
                   return "outEnd";
               default:
                   return "bestFit";
           }
       }
        /// <summary>
        /// Translates the enum position
        /// </summary>
        /// <param name="pos">The string value to translate</param>
        /// <returns>The enum value</returns>
       internal protected eLabelPosition GetPosEnum(string pos)
       {
           switch (pos)
           {
               case "b":
                   return eLabelPosition.Bottom;
               case "ctr":
                   return eLabelPosition.Center;
               case "inBase":
                   return eLabelPosition.InBase;
               case "inEnd":
                   return eLabelPosition.InEnd;
               case "l":
                   return eLabelPosition.Left;
               case "r":
                   return eLabelPosition.Right;
               case "t":
                   return eLabelPosition.Top;
               case "outEnd":
                   return eLabelPosition.OutEnd;
               default:
                   return eLabelPosition.BestFit;
           }
       }
    #endregion
    }
}
