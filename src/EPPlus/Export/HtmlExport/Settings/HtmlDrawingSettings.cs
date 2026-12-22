using EPPlus.DrawingRenderer.Svg;
using OfficeOpenXml.Drawing;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.Export.HtmlExport
{
    /// <summary>
    /// Drawing handler
    /// </summary>
    public class HtmlDrawingSettings
    {
        internal HtmlDrawingSettings()
        {

        }
        /// <summary>
        /// Option to handle if a drawing should be excluded or not. Return true to exclude the drawing.
        /// Applies to pictures, charts and shapes.
        /// </summary>
        public Func<ExcelDrawing, bool> ExcludeDrawingHandler { get; set; } = null;
        /// <summary>
        /// If a drawing should be included in the export or not. Only pictures and drawings with <see cref="ExcelDrawing.SupportsSvgExport"/> set to true will be included.
        /// Default is <see cref="eDrawingInclude.Include"/>.
        /// </summary>
        public eDrawingInclude Include = eDrawingInclude.Include;
        /// <summary>
        /// If charts should be included in the export. Only applies when <see cref="Include"/> includes drawings. Default is true.
        /// </summary>
        public bool IncludeCharts { get; set; } = true;
        /// <summary>
        /// If shapes should be included in the export. Only applies when <see cref="Include"/> includes drawings. Default is true.
        /// </summary>
        public bool IncludeShapes { get; set; } = true;
        /// <summary>
        /// When true (the default), a chart type that cannot be rendered yet is rendered as the closest supported chart type,
        /// for example a 3D column chart as a 2D column chart.
        /// When false, such charts are not included in the export.
        /// See <see cref="EPPlus.DrawingRenderer.Svg.SvgRenderOptions.UseFallbackForUnsupportedChartTypes"/>.
        /// This property will be removed when all chart types are supported.
        /// </summary>
        public bool UseFallbackForUnsupportedChartTypes { get; set; } = true;
        /// <summary>
        /// Sets the options used when charts and shapes are rendered to svg, for example <see cref="SvgRenderOptions.EmbedFonts"/> or <see cref="SvgRenderOptions.CoordinateDecimals"/>.
        /// <see cref="UseFallbackForUnsupportedChartTypes"/> of this object is used instead of the value set here.
        /// <see cref="SvgRenderOptions.Width"/> and <see cref="SvgRenderOptions.Height"/> are ignored, as the drawings are placed in the cells with their own size.
        /// Note that when <see cref="Include"/> is <see cref="eDrawingInclude.Include"/> or <see cref="eDrawingInclude.IncludeInCssOnly"/>, the svg is used as an image,
        /// which can use the fonts installed on the viewer's machine but not the web fonts of the page.
        /// With <see cref="SvgRenderOptions.EmbedFonts"/> false (the default) the text is drawn with the fonts the viewer has installed.
        /// Set it to true to embed the fonts the text is measured with, so the output does not depend on the viewer's fonts.
        /// </summary>
        public Action<SvgRenderOptions> SvgOptions { get; set; } = null;

        /// <summary>
        /// The value of <see cref="HtmlExportSettings.SubstituteWebFonts"/>. Kept here because the svg
        /// rendering and the css translators only get the drawing settings of the export.
        /// </summary>
        internal bool SubstituteWebFonts { get; set; } = true;
        /// <summary>
        /// If a chart or shape that fails to render should stop the export with an exception.
        /// Default is false, which leaves the drawing out and continues the export.
        /// </summary>
    
        /// <summary>
        /// If a chart or shape that fails to render should stop the export with an exception.
        /// Default is false, which leaves the drawing out and continues the export.
        /// </summary>
        public bool ThrowOnDrawingRenderError { get; set; } = false;
        /// <summary>
        /// If the drawing image should be added as absolut or relative in the css.
        /// </summary>
        public eDrawingPosition Position { get; set; } = eDrawingPosition.Relative;
        /// <summary>
        /// If the margin in pixels from the top corner should be used. 
        /// If this property is set to true, the cells vertical alignment will be set to 'top', 
        /// otherwise alignment will be set to middle.
        /// </summary>
        public bool AddMarginTop { get; set; } = false;
        /// <summary>
        /// If the margin in pixels from the left corner should be used.
        /// If this property is set to true, the cells text alignment will be set to 'left', 
        /// otherwise alignment will be set to center.
        /// </summary>
        public bool AddMarginLeft { get; set; } = false;
        /// <summary>
        /// If set to true the original size of the image is used, 
        /// otherwise the size in the workbook is used. Default is false.
        /// </summary>
        public bool KeepOriginalSizeOnPictures { get; set; } = false;
        /// <summary>
        /// Exclude settings 
        /// </summary>
        public PictureCssExclude PictureCssExclude { get; } = new PictureCssExclude();
        /// <summary>
        /// Adds the Blip name as Id for the img element in the HTML.
        /// Characters [A-Z][0-9]-_ are allowed. The first character allows [A-Z]_. 
        /// Other characters will be replaced with an hyphen (-).
        /// </summary>
        public bool AddNameAsId
        {
            get;
            set;
        } = true;
        /// <summary>
        /// If pictures that are only linked to an external file, and not embedded in the package, should be included.
        /// When set to true, EPPlus reads the linked image file during the export, from the path stored in the workbook.
        /// This includes UNC paths and network drives.
        /// A relative path is resolved against the directory of the workbook file, see <see cref="ExcelPackage.File"/>.
        /// If the package was loaded from a stream and has no file, pictures with a relative path are left out.
        /// Web addresses, like http, are not supported.
        /// A linked picture that can't be read is left out of the export.
        /// Default is false.
        /// <para>
        /// The path of a linked picture comes from the workbook and is read without any restrictions.
        /// Only set this property to true for workbooks from a trusted source, as a workbook can link to any file or network location
        /// that is reachable by the process, and the content of the file will be written to the exported html.
        /// Reading a file on a remote server may also send the credentials of the process to that server.
        /// </para>
        /// </summary>
        public bool IncludeLinkedPictures { get; set; } = false;
        /// <summary>
        /// Reset the setting to it's default values.
        /// </summary>
        public void ResetToDefault()
        {
            Include = eDrawingInclude.Include;
            IncludeCharts = true;
            IncludeShapes = true;
            UseFallbackForUnsupportedChartTypes = true;
            ExcludeDrawingHandler = null;
            SvgOptions = null;
            ThrowOnDrawingRenderError = false;
            Position = eDrawingPosition.Relative;
            AddMarginLeft = false;
            AddMarginTop = false;
            KeepOriginalSizeOnPictures = false;
            IncludeLinkedPictures = false;
            PictureCssExclude.ResetToDefault();
        }
        /// <summary>
        /// Copy the values from another settings object.
        /// </summary>
        /// <param name="copy">The object to copy.</param>
        public void Copy(HtmlDrawingSettings copy)
        {
            Include = copy.Include;
            IncludeCharts = copy.IncludeCharts;
            IncludeShapes = copy.IncludeShapes;
            UseFallbackForUnsupportedChartTypes = copy.UseFallbackForUnsupportedChartTypes;
            ExcludeDrawingHandler = copy.ExcludeDrawingHandler;
            SvgOptions = copy.SvgOptions;
            ThrowOnDrawingRenderError = copy.ThrowOnDrawingRenderError;
            Position = copy.Position;
            AddMarginLeft = copy.AddMarginLeft;
            AddMarginTop = copy.AddMarginTop;
            KeepOriginalSizeOnPictures = copy.KeepOriginalSizeOnPictures;
            IncludeLinkedPictures = copy.IncludeLinkedPictures;
            PictureCssExclude.Copy(copy.PictureCssExclude);
        }
    }
}
