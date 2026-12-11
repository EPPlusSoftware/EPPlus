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
using OfficeOpenXml.Drawing.Interfaces;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.Packaging;
using System;
using System.Globalization;
using System.IO;
using System.Xml;

namespace OfficeOpenXml.Drawing.Style.Fill
{
    /// <summary>
    /// A picture fill for a drawing
    /// </summary>
    public class ExcelDrawingBlipFill : ExcelDrawingFillBase, IPictureContainer
    {
        string[] _schemaNodeOrder;
        private readonly IPictureRelationDocument _pictureRelationDocument;
        internal ExcelDrawingBlipFill(IPictureRelationDocument pictureRelationDocument, XmlNamespaceManager nsm, XmlNode topNode, string fillPath, string[] schemaNodeOrder, Action initXml) : base(nsm, topNode, fillPath, initXml)
        {
            _schemaNodeOrder = schemaNodeOrder;
            _pictureRelationDocument = pictureRelationDocument;
            Image = new ExcelImage(this);
            GetXml();
            //A blipFill read from the package keeps its xml untouched on save unless a property is changed.
            //The image itself is written directly to the xml when it is set.
            if (topNode != null && (topNode.HasChildNodes || (topNode.Attributes != null && topNode.Attributes.Count > 0)))
            {
                _loadedState = GetState();
            }
        }

        string _loadedState = null;
        private string GetState()
        {
            var ci = CultureInfo.InvariantCulture;
            var sb = new System.Text.StringBuilder();
            sb.Append(Stretch);
            AppendRect(sb, "|so:", StretchOffset, ci);
            AppendRect(sb, "|sr:", SourceRectangle, ci);
            if (Tile != null)
            {
                sb.Append("|tile:").Append(Tile.Alignment).Append(',').Append(Tile.FlipMode).Append(',')
                  .Append(Tile.HorizontalRatio.ToString("R", ci)).Append(',').Append(Tile.VerticalRatio.ToString("R", ci)).Append(',')
                  .Append(Tile.HorizontalOffset.ToString("R", ci)).Append(',').Append(Tile.VerticalOffset.ToString("R", ci));
            }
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
        /// The image used in the fill operation.
        /// </summary>
        public ExcelImage Image { get; }
        /// <summary>
        /// The image should be stretched to fill the target.
        /// </summary>
        public bool Stretch { get; set; } = false;
        /// <summary>
        /// Offset in percentage from the edge of the shapes bounding box. This property only apply when Stretch is set to true.        
        /// <seealso cref="Stretch"/>
        /// </summary>
        public ExcelDrawingRectangle StretchOffset { get; private set; } = new ExcelDrawingRectangle(0);
        /// <summary>
        /// The portion of the image to be used for the fill.
        /// Offset values are in percentage from the borders of the image
        /// </summary>
        public ExcelDrawingRectangle SourceRectangle { get; private set; } = new ExcelDrawingRectangle(0);
        /// <summary>
        /// The image should be tiled to fill the available space
        /// </summary>
        public ExcelDrawingBlipFillTile Tile
        {
            get;
            private set;
        } = new ExcelDrawingBlipFillTile();
        /// <summary>
        /// The type of fill
        /// </summary>
        public override eFillStyle Style
        {
            get
            {
                return eFillStyle.BlipFill;
            }
        }
        ExcelDrawingBlipEffects _effects=null;
        /// <summary>
        /// Blip fill effects
        /// </summary>
        public ExcelDrawingBlipEffects Effects
        {
            get
            {
                if(_effects==null)
                {
                    _effects = new ExcelDrawingBlipEffects(_nsm, _topNode.SelectSingleNode("a:blip", _nsm));
                }
                return _effects;
            }
        }
        internal override string NodeName
        {
            get
            {
                return "a:blipFill";
            }
        }

        internal override void GetXml()
        {
            var relId = _xml.GetXmlNodeString("a:blip/@r:embed");
            if (!string.IsNullOrEmpty(relId))
            {
                var img = PictureStore.GetPicture(relId, this, out string contentType, out ePictureType pictureType);
                Image.Type = pictureType;
                Image.ImageBytes = img;
                Image.Bounds = PictureStore.GetImageBounds(img, pictureType, _pictureRelationDocument.Package);
                ContentType = contentType;
            }
            SourceRectangle = new ExcelDrawingRectangle(_xml, "a:srcRect/", 0);
            Stretch = _xml.ExistsNode("a:stretch");
            if (Stretch)
            {
                StretchOffset = new ExcelDrawingRectangle(_xml, "a:stretch/a:fillRect/", 0);
            }

            Tile = new ExcelDrawingBlipFillTile(_xml);
        }

        internal override void SetXml(XmlNamespaceManager nsm, XmlNode node)
        {
            _initXml?.Invoke();
            if (_xml == null) InitXml(nsm, node.FirstChild, "");
            CheckTypeChange(NodeName);

            if (SourceRectangle.BottomOffset != 0) _xml.SetXmlNodePercentage("a:srcRect/@b", SourceRectangle.BottomOffset);
            if (SourceRectangle.TopOffset != 0) _xml.SetXmlNodePercentage("a:srcRect/@t", SourceRectangle.TopOffset);
            if (SourceRectangle.LeftOffset != 0) _xml.SetXmlNodePercentage("a:srcRect/@l", SourceRectangle.LeftOffset);
            if (SourceRectangle.RightOffset != 0) _xml.SetXmlNodePercentage("a:srcRect/@r", SourceRectangle.RightOffset);

            if (Tile.Alignment != null && Tile.FlipMode != null)
            {
                if (Tile.Alignment.HasValue) _xml.SetXmlNodeString("a:tile/@algn", Tile.Alignment.Value.TranslateString());
                if (Tile.FlipMode.HasValue) _xml.SetXmlNodeString("a:tile/@flip", Tile.FlipMode.Value.ToString().ToLower());
                _xml.SetXmlNodePercentage("a:tile/@sx", Tile.HorizontalRatio, false);
                _xml.SetXmlNodePercentage("a:tile/@sy", Tile.VerticalRatio, false);
                _xml.SetXmlNodeString("a:tile/@tx", (Tile.HorizontalOffset * ExcelDrawing.EMU_PER_PIXEL).ToString(CultureInfo.InvariantCulture));
                _xml.SetXmlNodeString("a:tile/@ty", (Tile.VerticalOffset * ExcelDrawing.EMU_PER_PIXEL).ToString(CultureInfo.InvariantCulture));
            }

            if (Stretch)
            {
                _xml.SetXmlNodePercentage("a:stretch/a:fillRect/@b", StretchOffset.BottomOffset);
                _xml.SetXmlNodePercentage("a:stretch/a:fillRect/@t", StretchOffset.TopOffset);
                _xml.SetXmlNodePercentage("a:stretch/a:fillRect/@l", StretchOffset.LeftOffset);
                _xml.SetXmlNodePercentage("a:stretch/a:fillRect/@r", StretchOffset.RightOffset);
            }
        }

        internal override void UpdateXml()
        {
            //Nothing changed since the fill was read, so leave the xml as it is.
            if (_loadedState != null && _xml != null && _loadedState == GetState()) return;

            SetXml(_xml.NameSpaceManager, _xml.TopNode);
        }

        internal void AddImage(FileInfo file)
        {
            if (!file.Exists)
            {
                throw (new ArgumentException($"File {file.FullName} does not exist."));
            }
            var img = File.ReadAllBytes(file.FullName);
            var extension = file.Extension;
            ContentType = PictureStore.GetContentType(extension);
            Image.SetImage(img, PictureStore.GetPictureType(extension));
        }
        #region IPictureContainer

        string IPictureContainer.ImageHash
        {
            get;
            set;
        }
        Uri IPictureContainer.UriPic
        {
            get;
            set;
        }
        ZipPackageRelationship IPictureContainer.RelPic
        {
            get;
            set;
        }
        void IPictureContainer.SetNewImage()
        {
            IPictureContainer container = this;
            //Create relationship
            _xml.SetXmlNodeString("a:blip/@r:embed", container.RelPic.Id);
        }
        void IPictureContainer.RemoveImage()
        {
            IPictureContainer container = this;
            _pictureRelationDocument.Package.PictureStore.RemoveImage(container.ImageHash, this);
            _pictureRelationDocument.RelatedPart.DeleteRelationship(container.RelPic.Id);
            _pictureRelationDocument.Hashes.Remove(container.ImageHash);
        }
        internal string ContentType
        {
            get;
            set;
        }

        IPictureRelationDocument IPictureContainer.RelationDocument { get => _pictureRelationDocument; }
#endregion
    }
}
