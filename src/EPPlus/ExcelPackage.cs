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
using System;
using System.Xml;
using System.IO;
using System.Collections.Generic;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Utils;
using OfficeOpenXml.Encryption;
using OfficeOpenXml.Utils.CompundDocument;
using OfficeOpenXml.Compatibility;
using System.Text;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Constants;
using OfficeOpenXml.Configuration;
using OfficeOpenXml.EventArguments;
using OfficeOpenXml.Utils.FileUtils;
#if (!NET35)
using OfficeOpenXml.SensitivityLabels;
#endif

#if (Core)
using Microsoft.Extensions.Configuration;
#endif
namespace OfficeOpenXml
{
    /// <summary>
    /// Represents an Excel XLSX file package.  
    /// This is the top-level object to access all parts of the document.
    /// </summary>
    /// <remarks>
    /// <example>
    /// <code>
	///     FileInfo newFile = new FileInfo(outputDir.FullName + @"\sample1.xlsx");
	/// 	if (newFile.Exists)
	/// 	{
	/// 		newFile.Delete();  // ensures we create a new workbook
	/// 		newFile = new FileInfo(outputDir.FullName + @"\sample1.xlsx");
	/// 	}
	/// 	using (ExcelPackage package = new ExcelPackage(newFile))
    ///     {
    ///         // add a new worksheet to the empty workbook
    ///         ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("Inventory");
    ///         //Add the headers
    ///         worksheet.Cells[1, 1].Value = "ID";
    ///         worksheet.Cells[1, 2].Value = "Product";
    ///         worksheet.Cells[1, 3].Value = "Quantity";
    ///         worksheet.Cells[1, 4].Value = "Price";
    ///         worksheet.Cells[1, 5].Value = "Value";
    ///
    ///         //Add some items...
    ///         worksheet.Cells["A2"].Value = "12001";
    ///         worksheet.Cells["B2"].Value = "Nails";
    ///         worksheet.Cells["C2"].Value = 37;
    ///         worksheet.Cells["D2"].Value = 3.99;
    ///
    ///         worksheet.Cells["A3"].Value = "12002";
    ///         worksheet.Cells["B3"].Value = "Hammer";
    ///         worksheet.Cells["C3"].Value = 5;
    ///         worksheet.Cells["D3"].Value = 12.10;
    ///
    ///         worksheet.Cells["A4"].Value = "12003";
    ///         worksheet.Cells["B4"].Value = "Saw";
    ///         worksheet.Cells["C4"].Value = 12;
    ///         worksheet.Cells["D4"].Value = 15.37;
    ///
    ///         //Add a formula for the value-column
    ///         worksheet.Cells["E2:E4"].Formula = "C2*D2";
    ///
    ///            //Ok now format the values;
    ///         using (var range = worksheet.Cells[1, 1, 1, 5]) 
    ///          {
    ///             range.Style.Font.FontBold = true;
    ///             range.Style.Fill.PatternType = ExcelFillStyle.Solid;
    ///             range.Style.Fill.BackgroundColor.SetColor(Color.DarkBlue);
    ///             range.Style.Font.Color.SetColor(Color.White);
    ///         }
    ///
    ///         worksheet.Cells["A5:E5"].Style.Border.Top.Style = ExcelBorderStyle.Thin;
    ///         worksheet.Cells["A5:E5"].Style.Font.FontBold = true;
    ///
    ///         worksheet.Cells[5, 3, 5, 5].Formula = string.Format("SUBTOTAL(9,{0})", new ExcelAddress(2,3,4,3).Address);
    ///         worksheet.Cells["C2:C5"].Style.Numberformat.Format = "#,##0";
    ///         worksheet.Cells["D2:E5"].Style.Numberformat.Format = "#,##0.00";
    ///
    ///         //Create an autofilter for the range
    ///         worksheet.Cells["A1:E4"].AutoFilter = true;
    ///
    ///         worksheet.Cells["A1:E5"].AutoFitColumns(0);
    ///
    ///         // lets set the header text 
    ///         worksheet.HeaderFooter.oddHeader.CenteredText = "&amp;24&amp;U&amp;\"Arial,Regular FontBold\" Inventory";
    ///         // add the page number to the footer plus the total number of pages
    ///         worksheet.HeaderFooter.oddFooter.RightAlignedText =
    ///         string.Format("Page {0} of {1}", ExcelHeaderFooter.PageNumber, ExcelHeaderFooter.NumberOfPages);
    ///         // add the sheet name to the footer
    ///         worksheet.HeaderFooter.oddFooter.CenteredText = ExcelHeaderFooter.SheetName;
    ///         // add the file path to the footer
    ///         worksheet.HeaderFooter.oddFooter.LeftAlignedText = ExcelHeaderFooter.FilePath + ExcelHeaderFooter.FileName;
    ///
    ///         worksheet.PrinterSettings.RepeatRows = worksheet.Cells["1:2"];
    ///         worksheet.PrinterSettings.RepeatColumns = worksheet.Cells["A:G"];
    ///
    ///          // Change the sheet view to show it in page layout mode
    ///           worksheet.View.PageLayoutView = true;
    ///
    ///         // set some document properties
    ///         package.Workbook.Properties.Title = "Invertory";
    ///         package.Workbook.Properties.Author = "Jan Källman";
    ///         package.Workbook.Properties.Comments = "This sample demonstrates how to create an Excel 2007 workbook using EPPlus";
    ///
    ///         // set some extended property values
    ///         package.Workbook.Properties.Company = "AdventureWorks Inc.";
    ///
    ///         // set some custom property values
    ///         package.Workbook.Properties.SetCustomPropertyValue("Checked by", "Jan Källman");
    ///         package.Workbook.Properties.SetCustomPropertyValue("AssemblyName", "EPPlus");
    ///
    ///         // save our new workbook and we are done!
    ///         package.Save();
    ///
    ///       }
    ///
    ///       return newFile.FullName;
    /// </code>
    /// More samples can be found at  <a href="https://github.com/EPPlusSoftware/EPPlus/">https://github.com/EPPlusSoftware/EPPlus/</a>
    /// </example>
    /// </remarks>
	public sealed partial class ExcelPackage : IDisposable
    {
        internal bool _isDisposed = false;
        internal const bool preserveWhitespace = false;
        Stream _stream = null;
        private bool _isExternalStream = false;
        internal ExcelPackage _loadedPackage = null;
#if(Core)
        internal static IConfiguration Configuration { get; private set; }
#endif
        #region Properties
        /// <summary>
        /// Extension Schema types
        /// </summary>
        internal const string schemaXmlExtension = "application/xml";
        internal const string schemaRelsExtension = "application/vnd.openxmlformats-package.relationships+xml";
        /// <summary>
		/// Main Xml schema name
		/// </summary>
        internal const string schemaWorkbook = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

        internal const string schemaMain = @"http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        /// <summary>
        /// Relationship schema name
        /// </summary>
        internal const string schemaRelationships = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal const string packageSchemaRelationships = @"http://schemas.openxmlformats.org/package/2006/relationships";                                
        internal const string schemaDrawings = @"http://schemas.openxmlformats.org/drawingml/2006/main";
        internal const string schemaSheetDrawings = @"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        internal const string schemaMarkupCompatibility = @"http://schemas.openxmlformats.org/markup-compatibility/2006";
        internal const string schemaChart14 = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";

        internal const string schemaMicrosoftVml = @"urn:schemas-microsoft-com:vml";
        internal const string schemaMicrosoftOffice = "urn:schemas-microsoft-com:office:office";
        internal const string schemaMicrosoftExcel = "urn:schemas-microsoft-com:office:excel";

        internal const string schemaChart = @"http://schemas.openxmlformats.org/drawingml/2006/chart";
        internal const string schemaChart2012 = @"http://schemas.microsoft.com/office/drawing/2012/chart";
        internal const string schemaChart2014 = @"http://schemas.microsoft.com/office/drawing/2014/chart";
        internal const string schemaChart201703 = @"http://schemas.microsoft.com/office/drawing/2017/03/chart";
        internal const string schemaHyperlink = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
        internal const string schemaComment = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
        internal const string schemaImage = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
        internal const string schemaThemeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
        internal const string schemaMetadata = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
        internal const string schemaChartStyle = "http://schemas.microsoft.com/office/drawing/2012/chartStyle";
        internal const string schemaChartDrawing = @"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";


        //Chart styling
        internal const string schemaChartStyleRelationships = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
        internal const string schemaChartColorStyleRelationships = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";

        internal const string schemaThemeOverrideRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride";

        //Office properties
        internal const string schemaCore = @"http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
        internal const string schemaExtended = @"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        internal const string schemaCustom = @"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
        internal const string schemaDc = @"http://purl.org/dc/elements/1.1/";
        internal const string schemaDcTerms = @"http://purl.org/dc/terms/";
        internal const string schemaDcmiType = @"http://purl.org/dc/dcmitype/";
        internal const string schemaXsi = @"http://www.w3.org/2001/XMLSchema-instance";
        internal const string schemaVt = @"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

        internal const string schemaMainX14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        internal const string schemaMainX15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
        internal const string schemaMainXm = "http://schemas.microsoft.com/office/excel/2006/main";
        internal const string schemaXr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        internal const string schemaXr2 = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2";
        internal const string schemaXr3 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3";

        internal const string schemaX14AlternateContent = @"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

        //Chart Ex
        internal const string schemaMc2006 = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        internal const string schemaChartExMain = "http://schemas.microsoft.com/office/drawing/2014/chartex";
        internal const string schemaChartEx2015_9_8 = "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex";
        internal const string schemaChartEx2015_10_21 = "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex";
        internal const string schemaChartEx2016_5_10 = "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex";
        internal const string schemaChartExRelationships = "http://schemas.microsoft.com/office/2014/relationships/chartEx";

        internal const string schemaSlicer = "http://schemas.microsoft.com/office/drawing/2012/slicer";
        internal const string schemaDrawings2010 = "http://schemas.microsoft.com/office/drawing/2010/main";
        internal const string schemaSlicer2010 = "http://schemas.microsoft.com/office/drawing/2010/slicer";
        internal const string schemaRelationshipsSlicer = "http://schemas.microsoft.com/office/2007/relationships/slicer";
        internal const string schemaRelationshipsSlicerCache = "http://schemas.microsoft.com/office/2007/relationships/slicerCache";
        //Threaded comments
        internal const string schemaThreadedComments = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
        internal const string schemaThreadedComment = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
        //Persons
        internal const string schemaPersonsRelationShips = "http://schemas.microsoft.com/office/2017/10/relationships/person";

        // Richdata (used in worksheet.sortstate)
        internal const string schemaRichData2 = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2";
        internal const string schemaDynamicArrays = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
        internal const string schemaMipLabelMetadata = "http://schemas.microsoft.com/office/2020/mipLabelMetadata";

        //Package reference
        private Packaging.ZipPackage _zipPackage;
        internal ExcelWorkbook _workbook;
        /// <summary>
        /// Maximum number of columns in a worksheet (16384). 
        /// </summary>
        public const int MaxColumns = 16384;
        /// <summary>
        /// Maximum number of rows in a worksheet (1048576). 
        /// </summary>
        public const int MaxRows = 1048576;

        internal readonly List<Action> BeforeSave = new List<Action>();
        private static ExcelPackageConfiguration _configuration = new ExcelPackageConfiguration();
        internal static ExcelPackageConfiguration GlobalConfiguration => _configuration;
        private List<ExcelInitializationError> _initErrors = new List<ExcelInitializationError>();
        #endregion
        #region ExcelPackage Constructors
        /// <summary>
        /// Create a new instance of the ExcelPackage. 
        /// Output is accessed through the Stream property, using the <see cref="SaveAs(FileInfo)"/> method or later set the <see cref="File" /> property.
        /// </summary>
        public ExcelPackage()
        {
            Init();
            ConstructNewFile(null);
        }
        /// <summary>
		/// Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
		/// </summary>
		/// <param name="newFile">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
        public ExcelPackage(FileInfo newFile)
        {
            Init();
            File = newFile;
            ConstructNewFile(null);
        }


        /// <summary>
		/// Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
		/// </summary>
		/// <param name="path">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
        public ExcelPackage(string path)
            : this(new FileInfo(path))
        { }

#if (Core)
        /// <summary>
        /// Create a new instance of the ExcelPackage. 
        /// Output is accessed through the Stream property, using the <see cref="SaveAs(FileInfo)"/> method or later set the <see cref="File" /> property.
        /// <param name="configuration">An instance of <see cref="IConfiguration"/> provided by the hosting application.</param>
        /// </summary>
        public ExcelPackage(IConfiguration configuration)
        {
            Configuration = configuration;
            Init();
            ConstructNewFile(null);
        }
        /// <summary>
        ///  Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
        /// </summary>
        /// <param name="newFile">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
        /// <param name="configuration">An instance of <see cref="IConfiguration"/> provided by the hosting application.</param>
        public ExcelPackage(FileInfo newFile, IConfiguration configuration)
        {
            Configuration = configuration;
            Init();
            File = newFile;
            ConstructNewFile(null);
        }
        /// <summary>
        ///  Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
        /// </summary>
        /// <param name="path">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
        /// <param name="configuration">An instance of <see cref="IConfiguration"/> provided by the hosting application.</param>
        public ExcelPackage(string path, IConfiguration configuration)
            : this(new FileInfo(path), configuration)
        { }

        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
        /// </summary>
        /// <param name="newFile">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
        /// <param name="password">Password for an encrypted package</param>
        /// <param name="configuration">An instance of <see cref="IConfiguration"/> provided by the hosting application.</param>
        public ExcelPackage(FileInfo newFile, string password, IConfiguration configuration)
        {
            Configuration = configuration;
            Init();
            File = newFile;
            ConstructNewFile(password);
        }

        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing template.
        /// If newFile exists, it will be overwritten when the Save method is called
        /// </summary>
        /// <param name="newFile">The name of the Excel file to be created</param>
        /// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
        /// <param name="configuration">An instance of <see cref="IConfiguration"/> provided by the hosting application.</param>
        public ExcelPackage(FileInfo newFile, FileInfo template, IConfiguration configuration)
        {
            Configuration = configuration;
            Init();
            File = newFile;
            CreateFromTemplate(template, null);
        }

        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing template.
        /// If newFile exists, it will be overwritten when the Save method is called
        /// </summary>
        /// <param name="newFile">The name of the Excel file to be created</param>
        /// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
        /// <param name="password">Password to decrypted the template</param>
        /// <param name="configuration">An instance of <see cref="IConfiguration"/> provided by the hosting application.</param>
        public ExcelPackage(FileInfo newFile, FileInfo template, string password, IConfiguration configuration)
        {
            Configuration = configuration;
            Init();
            File = newFile;
            CreateFromTemplate(template, password);
        }

        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a stream
        /// </summary>
        /// <param name="newStream">The stream object can be empty or contain a package. The stream must be Read/Write</param>
        /// /// <param name="configuration">An instance of <see cref="IConfiguration"/> provided by the hosting application.</param>
        public ExcelPackage(Stream newStream, IConfiguration configuration)
        {
            Configuration = configuration;
            Init();
            if (newStream.CanSeek && newStream.Length == 0)
            {
                _stream = newStream;
                _isExternalStream = true;
                ConstructNewFile(null);
            }
            else
            {
                Load(newStream);
            }
        }
#endif
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
        /// </summary>
        /// <param name="newFile">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
        /// <param name="password">Password for an encrypted package</param>
        public ExcelPackage(FileInfo newFile, string password)
        {
            Init();
            File = newFile;
            ConstructNewFile(password);
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
        /// </summary>
        /// <param name="path">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
        /// <param name="password">Password for an encrypted package</param>
        public ExcelPackage(string path, string password)
            : this(new FileInfo(path), password)
        { }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing template.
        /// If newFile exists, it will be overwritten when the Save method is called
        /// </summary>
        /// <param name="newFile">The name of the Excel file to be created</param>
        /// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
        public ExcelPackage(FileInfo newFile, FileInfo template)
        {
            Init();
            File = newFile;
            CreateFromTemplate(template, null);
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing template.
        /// If newFile exists, it will be overwritten when the Save method is called
        /// </summary>
        /// <param name="newFile">The name of the Excel file to be created</param>
        /// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
        /// <param name="password">Password to decrypted the template</param>
        public ExcelPackage(FileInfo newFile, FileInfo template, string password)
        {
            Init();
            File = newFile;
            CreateFromTemplate(template, password);
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing template.
        /// If newFile exists, it will be overwritten when the Save method is called
        /// </summary>
        /// <param name="newFilePath">The name of the Excel file to be created</param>
        /// <param name="templatePath">The name of the Excel template to use as the basis of the new Excel file</param>
        /// <param name="password">Password to decrypted the template</param>
        public ExcelPackage(string newFilePath, string templatePath, string password)
            : this(new FileInfo(newFilePath), new FileInfo(templatePath), password)
        { }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing template.
        /// </summary>
        /// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
        /// <param name="useStream">if true use a stream. If false create a file in the temp dir with a random name</param>
        public ExcelPackage(FileInfo template, bool useStream)
        {
            Init();
            CreateFromTemplate(template, null);
            if (useStream == false)
            {
                File = new FileInfo(Path.GetTempPath() + Guid.NewGuid().ToString() + ".xlsx");
            }
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a existing template.
        /// </summary>
        /// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
        /// <param name="useStream">if true use a stream. If false create a file in the temp dir with a random name</param>
        /// <param name="password">Password to decrypted the template</param>
        public ExcelPackage(FileInfo template, bool useStream, string password)
        {
            Init();
            CreateFromTemplate(template, password);
            if (useStream == false)
            {
                File = new FileInfo(Path.GetTempPath() + Guid.NewGuid().ToString() + ".xlsx");
            }
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a stream
        /// </summary>
        /// <param name="newStream">The stream object can be empty or contain a package. The stream must be Read/Write</param>
        public ExcelPackage(Stream newStream)
        {
            Init();
            if (newStream.CanSeek && newStream.Length == 0)
            {
                _stream = newStream;
                _isExternalStream = true;
                ConstructNewFile(null);
            }
            else
            {
                Load(newStream);
            }
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a stream
        /// </summary>
        /// <param name="newStream">The stream object can be empty or contain a package. The stream must be Read/Write</param>
        /// <param name="Password">The password to decrypt the document</param>
        public ExcelPackage(Stream newStream, string Password)
        {
            if (!(newStream.CanRead && newStream.CanWrite))
            {
                throw new Exception("The stream must be read/write");
            }

            Init();
            if (newStream.Length > 0)
            {
                Load(newStream, Password);
            }
            else
            {
                _stream = newStream;
                _isExternalStream = true;
                _zipPackage = new Packaging.ZipPackage(_stream);
                CreateBlankWb();
            }
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a stream
        /// </summary>
        /// <param name="newStream">The output stream. Must be an empty read/write stream.</param>
        /// <param name="templateStream">This stream is copied to the output stream at load</param>
        public ExcelPackage(Stream newStream, Stream templateStream)
        {
            if (newStream.CanSeek && newStream.Length > 0)
            {
                throw (new Exception("The output stream must be empty. Length > 0"));
            }
            else if (!(newStream.CanRead && newStream.CanWrite))
            {
                throw new Exception("The stream must be read/write");
            }
            Init();
            Load(templateStream, newStream, null);
        }
        /// <summary>
        /// Create a new instance of the ExcelPackage class based on a stream
        /// </summary>
        /// <param name="newStream">The output stream. Must be an empty read/write stream.</param>
        /// <param name="templateStream">This stream is copied to the output stream at load</param>
        /// <param name="Password">Password to decrypted the template</param>
        public ExcelPackage(Stream newStream, Stream templateStream, string Password)
        {
            if (newStream.Length > 0)
            {
                throw (new Exception("The output stream must be empty. Length > 0"));
            }
            else if (!(newStream.CanRead && newStream.CanWrite))
            {
                throw new Exception("The stream must be read/write");
            }
            Init();
            Load(templateStream, newStream, Password);
        }
        #endregion
        #region Events
        internal EventHandler<WorksheetValueMetadataReadEventArgs> WorksheetValueMetadataRead;
        #endregion

        internal void OnWorksheetValueMetadataRead(int worksheetIndex, int row, int col, uint vm)
        {
            var e = new WorksheetValueMetadataReadEventArgs(worksheetIndex, row, col, vm);
            WorksheetValueMetadataRead?.Invoke(this, e);
        }

        internal List<string> IgnorableNamespaceUris;

        /// <summary>
        /// Init values here
        /// </summary>
        private void Init()
        {
            DoAdjustDrawings = true;
#if (Core)
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);  //Add Support for codepage 1252

            var isWorksheets1Based = ExcelConfigurationReader.GetJsonConfigValue("EPPlus:ExcelPackage:Compatibility:IsWorksheets1Based", _configuration, _initErrors);

#else
            var isWorksheets1Based = ExcelConfigurationReader.GetValueFromAppSettings("EPPlus:ExcelPackage.Compatibility.IsWorksheets1Based", _configuration, _initErrors);
#endif
            if (isWorksheets1Based != null)
            {
                if (Boolean.TryParse(isWorksheets1Based.ToLowerInvariant(), out bool value))
                {
                    Compatibility.IsWorksheets1Based = value;
                }
            }

            IgnorableNamespaceUris = new() { schemaX14AlternateContent, schemaXr, schemaXr2, schemaXr3, };
        }

        /// <summary>
        /// Create a new file from a template
        /// </summary>
        /// <param name="template">An existing xlsx file to use as a template</param>
        /// <param name="password">The password to decrypt the package.</param>
        /// <returns></returns>
        private void CreateFromTemplate(FileInfo template, string password)
        {
            if (template != null) template.Refresh();
            if (template.Exists)
            {
                if (template.Length == 0)
                {
                    throw new IOException($"{template.FullName} cannot be a zero-byte file.");
                }
                if (_stream == null)
                    _stream = EPPlusMemoryManager.GetStream();

                var ms = EPPlusMemoryManager.GetStream();
                if(CompoundDocument.IsCompoundDocument(template))
                {
                    Encryption.IsEncrypted = true;
                    Encryption.Password = password ?? "";
                    var encrHandler = new EncryptedPackageHandler(this);
                    ms.Dispose();
                    ms = encrHandler.DecryptPackage(template, Encryption);
                    encrHandler = null;
                }
                else
                {
                    WriteFileToStream(template.FullName, ms);
                }
                try
                {
                    _zipPackage = new Packaging.ZipPackage(ms);
                }
                catch (Exception ex)
                {
                    if (password == null && CompoundDocument.IsCompoundDocument(ms))
                    {
                        throw new Exception("Cannot open the package. The package is an OLE compound document. If this is an encrypted package, please supply the password", ex);
                    }
                    else
                    {
                        throw;
                    }
                }
                finally
                {
                    //ms.Dispose(); Leave the memory stream. it's later used when reading directly from the zip stream when populating the worksheets. It's disposed later when the worksheets are loaded.
                }
            }
            else
                throw new Exception("Passed invalid TemplatePath to Excel Template");
            //return newFile;
        }
        private void ConstructNewFile(string password)
        {
            if (_stream == null) _stream = EPPlusMemoryManager.GetStream();
            if (File != null) File.Refresh();
            if (File != null && File.Exists && File.Length > 0)
            {
                MemoryStream ms;
                if(CompoundDocument.IsCompoundDocument(File))
                {
                    var encrHandler = new EncryptedPackageHandler(this);
                    Encryption.IsEncrypted = true;
                    Encryption.Password = password??"";
                    ms = encrHandler.DecryptPackage(File, Encryption);
                }
                else
                {
                    ms = EPPlusMemoryManager.GetStream();
                    WriteFileToStream(File.FullName, ms);
                }
                try
                {
                    _zipPackage = new ZipPackage(ms);
                }
                catch (Exception ex)
                {
                    if (password == null && CompoundDocument.IsCompoundDocument(File))
                    {
                        throw new Exception("Cannot open the package. The package is an OLE compound document. If this is an encrypted package, please supply the password", ex);
                    }
                    else
                    {
                        throw;
                    }
                }
            }
            else
            {
                _zipPackage = new ZipPackage();
                CreateBlankWb();
            }
        }
        /// <summary>
        /// Pull request from  perkuypers to read open Excel workbooks
        /// </summary>
        /// <param name="path">Path</param>
        /// <param name="stream">Stream</param>
        private static void WriteFileToStream(string path, MemoryStream stream)
        {
            using (var fileStream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                var buffer = new byte[4096];
                int read;
                while ((read = fileStream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    stream.Write(buffer, 0, read);
                }
            }
        }
        private void CreateBlankWb()
        {
            XmlDocument workbook = Workbook.WorkbookXml; // this will create the workbook xml in the package
            // create the relationship to the main part
            _zipPackage.CreateRelationship(UriHelper.GetRelativeUri(new Uri("/xl", UriKind.Relative), Workbook.WorkbookUri), Packaging.TargetMode.Internal, schemaRelationships + "/officeDocument");
        }
        PictureStore _pictureStore = null;
        internal PictureStore PictureStore
        {
            get
            {
                if (_pictureStore == null)
                {
                    _pictureStore = new PictureStore(this);
                }
                return _pictureStore;
            }
        }
        /// <summary>
        /// Returns a reference to the package
        /// </summary>
        internal Packaging.ZipPackage ZipPackage { get { return (_zipPackage); } }
        ExcelEncryption _encryption = null;
        /// <summary>
        /// Information how and if the package is encrypted
        /// </summary>
        public ExcelEncryption Encryption
        {
            get
            {
                if (_encryption == null)
                {
                    _encryption = new ExcelEncryption();
                }
                return _encryption;
            }
        }
        /// <summary>
        /// This property is obsolete in EPPlus 8, and will be removed in coming versions. 
        /// Please use the <see cref="License"/> property to configure the license.
        /// <see href="https://epplussoftware.com/developers/licensenotsetexception" />
        /// </summary>
        [Obsolete("Please use the static 'ExcelPackage.License' property to set the required license information from EPPlus 8 and later versions. For more info see http://epplussoftware.com/developers/licensenotsetexception.")]
        public static LicenseContext? LicenseContext
        {
            get
            {
                return null;
            }
            set
            {
                throw new LicenseContextPropertyObsoleteException("Please use the static 'ExcelPackage.License' property to set the required license information from EPPlus 8 and later versions. For more info see http://epplussoftware.com/developers/licensenotsetexception.");
            }
        }

        /// <summary>
        /// <para>
        /// Used to set the license EPPlus uses.
        /// </para>
        /// <para>
        /// For use within a commercial organization. Requires a license key which can be purchased at <see href="https://epplussoftware.com" />.<br/>
        /// <see cref="EPPlusLicense.SetCommercial(string)"/>
        /// </para>
        /// <para>
        /// For use within a non-commercial organization. The document will be tagged with the Polyform Noncommercial License.<br/>
        /// <see cref="EPPlusLicense.SetNonCommercialOrganization(string)"/>
        /// </para>
        /// <para>
        /// For personal non-commercial use. <br/>
        /// <see cref="EPPlusLicense.SetNonCommercialPersonal(string)"/>
        /// </para>
        /// </summary>
        public static EPPlusLicense License { get; } = new EPPlusLicense();            
        /// <summary>
        /// Returns a reference to the workbook component within the package.
        /// All worksheets and cells can be accessed through the workbook.
        /// </summary>
        public ExcelWorkbook Workbook
        {
            get
            {
                CheckNotDisposed();
                if (_workbook == null)
                {
                    if (License.IsLicenseSet(_initErrors) == false)
                    {
                        throw (new LicenseNotSetException("Please set the license using one of the methods on the static properszty ExcelPackage.License. See https://epplussoftware.com/developers/licensenotsetexception for more information"));
                    }
                    var nsm = CreateDefaultNSM();

                    _workbook = new ExcelWorkbook(this, nsm);

                    _workbook.GetDefinedNames();
                    _workbook.LoadPivotTableCaches();

                }
                return (_workbook);
            }
        }
        /// <summary>
        /// Global configuration for the ExcelPackage class
        /// </summary>
        /// <param name="configHandler"></param>
        public static void Configure(Action<ExcelPackageConfiguration> configHandler)
        {
            configHandler(_configuration);
#if(Core)
            if(_configuration.Configuration != null)
            {
                EPPlusLicense.SetConfiguration(_configuration.Configuration);
            }
#endif
        }
        /// <summary>
        /// Errors that has been logged during initialization of the ExcelPackage class.
        /// </summary>
        public IEnumerable<ExcelInitializationError> InitializationErrors
        {
            get
            {
                return _initErrors;
            }
        }
        /// <summary>
        /// Automatically adjust drawing size when column width/row height are adjusted, depending on the drawings editBy property.
        /// Default True
        /// </summary>
        public bool DoAdjustDrawings
        {
            get;
            set;
        }
        private XmlNamespaceManager CreateDefaultNSM()
        {
            //  Create a NamespaceManager to handle the default namespace, 
            //  and create a prefix for the default namespace:
            NameTable nt = new NameTable();
            var ns = new XmlNamespaceManager(nt);
            ns.AddNamespace(string.Empty, ExcelPackage.schemaMain);
            ns.AddNamespace("d", schemaMain);
            ns.AddNamespace("r", schemaRelationships);
            ns.AddNamespace("c", schemaChart);
            ns.AddNamespace("c15", schemaChart2012);
            ns.AddNamespace("c16", schemaChart2014);
            ns.AddNamespace("vt", schemaVt);
            // extended properties (app.xml)
            ns.AddNamespace("xp", schemaExtended);
            // custom properties
            ns.AddNamespace("ctp", schemaCustom);
            // core properties
            ns.AddNamespace("cp", schemaCore);
            // core property namespaces 
            ns.AddNamespace("dc", schemaDc);
            ns.AddNamespace("dcterms", schemaDcTerms);
            ns.AddNamespace("dcmitype", schemaDcmiType);
            ns.AddNamespace("xsi", schemaXsi);
            ns.AddNamespace("x14", schemaMainX14);
            ns.AddNamespace("x15", schemaMainX15);
            ns.AddNamespace("xm", schemaMainXm);
            ns.AddNamespace("xr", schemaXr);
            ns.AddNamespace("xr2", schemaXr2);
            ns.AddNamespace("mc", schemaMarkupCompatibility);
            ns.AddNamespace("tc", schemaThreadedComments);
            ns.AddNamespace("a14", schemaDrawings2010);
            ns.AddNamespace("xdr", schemaSheetDrawings);
            ns.AddNamespace("xda", schemaDynamicArrays);
            ns.AddNamespace("clbl", schemaMipLabelMetadata);
            ns.AddNamespace("xfpb", Schemas.schemaFeaturePropertyBag);
            ns.AddNamespace("xcalcf", Schemas.schemaCalcFeature);
            return ns;
        }
        #region SavePart
        /// <summary>
        /// Saves the XmlDocument into the package at the specified Uri.
        /// </summary>
        /// <param name="uri">The Uri of the component</param>
        /// <param name="xmlDoc">The XmlDocument to save</param>
        internal void SavePart(Uri uri, XmlDocument xmlDoc)
        {
            Packaging.ZipPackagePart part = _zipPackage.GetPart(uri);
            var stream = part.GetStream(FileMode.Create, FileAccess.Write);
            var xmlSettings = new XmlWriterSettings();
            var xmlWriter = XmlWriter.Create(stream, xmlSettings);
            xmlDoc.Save(xmlWriter);
        }
        #endregion

        #region Dispose
        /// <summary>
        /// Closes the package.
        /// </summary>
        public void Dispose()
        {
            if (_zipPackage != null)
            {
                if (_isExternalStream == false && _stream != null && (_stream.CanRead || _stream.CanWrite))
                {
                    _stream.Close();
                    _stream.Dispose();
					_stream = null;
				}

				_zipPackage.Close();
				_zipPackage.Dispose();
				if (_workbook != null)
                {
                    _workbook.Dispose();
                }

                    _zipPackage = null;
                File = null;
                _workbook = null;

                _isDisposed = true;
                if (Settings.DoGarbageCollectOnDispose)
                {
                    GC.Collect();
                }
            }
        }
        #endregion

        #region Save  // ExcelPackage save

        /// <summary>
        /// Saves all the components back into the package.
        /// This method recursively calls the Save method on all sub-components.
        /// We close the package after the save is done.
        /// </summary>
        public void Save()
        {
            CheckNotDisposed();
#if !NET35
            Workbook.ThrowIfCalculationCanceled();
#endif
            try
            {
                if (_stream is MemoryStream && _stream.Length > 0)
                {
                    //Close any open memory stream and "renew" them. This can occure if the package is saved twice. 
                    //The stream is left open on save to enable the user to read the stream-property.
                    //Non-MemoryStream streams will leave the closing to the user before saving a second time.
                    CloseStream();
                }

                //Invoke before save delegates
                foreach (var action in BeforeSave.ToArray())
                {
                    action.Invoke();
                }

                Workbook.Save();
#if (!NET35)
                if (_sensibilityLabels != null)
                {
                    _sensibilityLabels.SaveToXml();
                }
#endif
                if (File == null)
                {
                    if (Encryption.IsEncrypted && (Encryption.Version == EncryptionVersion.Standard || Encryption.Version == EncryptionVersion.Agile))
                    {
                        byte[] file;
                        using (var ms = EPPlusMemoryManager.GetStream())
                        {
                            _zipPackage.Save(ms);
                            file = ms.ToArray();
                        }
                        EncryptedPackageHandler eph = new EncryptedPackageHandler(this);
                        using (var msEnc = eph.EncryptPackage(file, Encryption))
                        {
                            StreamUtil.CopyStream(msEnc, ref _stream);
                        }
                    }
#if (!NET35)
                    else if (SensibilityLabels.Labels.Count > 0 && ExcelPackage.SensibilityLabelHandler != null)
                    {
                        using (var ms = EPPlusMemoryManager.GetStream())
                        {
                            _zipPackage.Save(ms);
                            _stream = SensibilityLabels.ApplyLabel(ms.ToArray()).ConfigureAwait(false).GetAwaiter().GetResult(); 
                        }
                    }
#endif
                    else
                    {
                        _zipPackage.Save(_stream);
                    }
                    _stream.Flush();
                    _zipPackage.Close();
                }
                else
                {
                    if (System.IO.File.Exists(File.FullName))
                    {
                        try
                        {
                            System.IO.File.Delete(File.FullName);
                        }
                        catch (Exception ex)
                        {
                            throw (new Exception(string.Format("Error overwriting file {0}", File.FullName), ex));
                        }
                    }

                    _zipPackage.Save(_stream);
                    _zipPackage.Close();
                    if (Stream is MemoryStream)
                    {
                        using (var fi = new FileStream(File.FullName, FileMode.Create))
                        {
                            //EncryptPackage
                            if (Encryption.IsEncrypted && (Encryption.Version == EncryptionVersion.Standard || Encryption.Version == EncryptionVersion.Agile))
                            {
                                byte[] file = ((MemoryStream)Stream).ToArray();
                                EncryptedPackageHandler eph = new EncryptedPackageHandler(this);

                                using (var ms = eph.EncryptPackage(file, Encryption))
                                {
                                    fi.Write(ms.ToArray(), 0, (int)ms.Length);
                                }
                            }
#if (!NET35)
                            else if (SensibilityLabels.Labels.Count > 0 && ExcelPackage.SensibilityLabelHandler != null)
                            {
                                var slStream = SensibilityLabels.ApplyLabel(((MemoryStream)Stream).ToArray()).ConfigureAwait(false).GetAwaiter().GetResult();
                                fi.Write(((MemoryStream)slStream).ToArray(), 0, (int)slStream.Length);
                            }
#endif
                            else
                            {
                                fi.Write(((MemoryStream)Stream).ToArray(), 0, (int)Stream.Length);
                            }
                            fi.Close();
                        }
                    }
                    else
                    {
                        System.IO.File.WriteAllBytes(File.FullName, GetAsByteArray(false));
                    }
                }
            }
            catch (Exception ex)
            {
                if (File == null)
                {
                    throw;
                }
                else
                {
                    throw (new InvalidOperationException(string.Format("Error saving file {0}", File.FullName), ex));
                }
            }
        }
        /// <summary>
        /// Saves all the components back into the package.
        /// This method recursively calls the Save method on all sub-components.
        /// The package is closed after it has ben saved
        /// Supply a password to encrypt the workbook with. 
        /// </summary>
        /// <param name="password">This parameter overrides the Workbook.Encryption.Password.</param>
        public void Save(string password)
        {
            Encryption.Password = password;
            Save();
        }
        /// <summary>
        /// Saves all the components back into the package.
        /// This method recursively calls the Save method on all sub-components.
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="options">An action used to configure the save options, for example saving the package as an Excel template.</param>
        public void Save(Action<EPPlusSaveOption> options)
        {
            var o = new EPPlusSaveOption();
            options.Invoke(o);

            Encryption.Password = o.Password;
            SaveAsTemplate = o.SaveAsTemplate;
            Save();
        }
        /// <summary>
        /// Saves the workbook to a new file
        /// The package is closed after it has been saved        
        /// </summary>
        /// <param name="file">The file location</param>
        public void SaveAs(FileInfo file)
        {
            File = file;
            Save();
        }
        /// <summary>
        /// Saves the workbook to a new file
        /// The package is closed after it has been saved        
        /// </summary>
        /// <param name="filePath">The file location</param>
        public void SaveAs(string filePath)
        {
            SaveAs(new FileInfo(filePath));
        }
        /// <summary>
        /// Saves the workbook to a new file
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="file">The file</param>
        /// <param name="password">The password to encrypt the workbook with. 
        /// This parameter overrides the Encryption.Password.</param>
        public void SaveAs(FileInfo file, string password)
        {
            File = file;
            Encryption.Password = password;
            Save();
        }
        /// <summary>
        /// Saves the workbook to a new file
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="filePath">The file</param>
        /// <param name="password">The password to encrypt the workbook with. 
        /// This parameter overrides the Encryption.Password.</param>
        public void SaveAs(string filePath, string password)
        {
            SaveAs(new FileInfo(filePath), password);
        }
        /// <summary>
        /// Copies the Package to the Outstream
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="OutputStream">The stream to copy the package to</param>
        public void SaveAs(Stream OutputStream)
        {
            File = null;
            Save();

            if (OutputStream != _stream)
            {
                StreamUtil.CopyStream(_stream, ref OutputStream);
            }
        }
        /// <summary>
        /// Copies the Package to the Outstream
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="OutputStream">The stream to copy the package to</param>
        /// <param name="password">The password to encrypt the workbook with. 
        /// This parameter overrides the Encryption.Password.</param>
        public void SaveAs(Stream OutputStream, string password)
        {
            Encryption.Password = password;
            SaveAs(OutputStream);
        }
        /// <summary>
        /// Saves the workbook to a new file
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="filePath">The file location</param>
        /// <param name="options">An action used to configure the save options, for example saving the package as an Excel template.</param>
        public void SaveAs(string filePath, Action<EPPlusSaveOption> options)
        {
            var o = new EPPlusSaveOption();
            options.Invoke(o);

            Encryption.Password = o.Password;
            SaveAsTemplate = o.SaveAsTemplate;

            SaveAs(new FileInfo(filePath)); 
        }
        /// <summary>
        /// Saves the workbook to a new file
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="file">The file</param>
        /// <param name="options">An action used to configure the save options, for example saving the package as an Excel template.</param>
        public void SaveAs(FileInfo file, Action<EPPlusSaveOption> options)
        {
            var o = new EPPlusSaveOption();
            options.Invoke(o);

            File = file;
            Encryption.Password = o.Password;
            SaveAsTemplate = o.SaveAsTemplate;
            Save();
        }
        /// <summary>
        /// Copies the Package to the Outstream
        /// The package is closed after it has been saved
        /// </summary>
        /// <param name="OutputStream">The stream to copy the package to</param>
        /// <param name="options">An action used to configure the save options, for example saving the package as an Excel template.</param>
        public void SaveAs(Stream OutputStream, Action<EPPlusSaveOption> options)
        {
            var o = new EPPlusSaveOption();
            options.Invoke(o);
            Encryption.Password = o.Password;
            SaveAsTemplate = o.SaveAsTemplate;
            SaveAs(OutputStream);
        }
        /// <summary>
        /// The output file. Null if no file is used
        /// </summary>
        public FileInfo File { get; set; } = null;
        /// <summary>
        /// Close the internal stream
        /// </summary>
        internal void CloseStream()
        {
            // Issue15252: Clear output buffer
            if (_stream != null)
            {
                _stream.Close();
                _stream.Dispose();
            }

            _stream = EPPlusMemoryManager.GetStream();
        }
        /// <summary>
        /// The output stream. This stream is the not the encrypted package.
        /// To get the encrypted package use the SaveAs(stream) method.
        /// </summary>
        public Stream Stream
        {
            get
            {
                return _stream;
            }
        }
#endregion
        /// <summary>
        /// Compression option for the package
        /// </summary>        
        public CompressionLevel Compression
        {
            get
            {
                return ZipPackage.Compression;
            }
            set
            {
                ZipPackage.Compression = value;
            }
        }

        /// <summary>
        /// If true, the package is saved as an Excel template (.xltx, or .xltm if the workbook 
        /// contains a VBA project). If false, it is saved as a standard Excel workbook 
        /// (.xlsx/.xlsm). Default is false.
        /// </summary>
        /// <remarks>
        /// This value is not derived from a loaded package, so a template that is loaded and saved 
        /// again becomes a standard workbook unless this is set to true. This mirrors how Excel 
        /// handles templates.
        /// </remarks>
        public bool SaveAsTemplate { get; set; } = false;   

        CompatibilitySettings _compatibility = null;
        /// <summary>
        /// Compatibility settings for older versions of EPPlus.
        /// </summary>
        public CompatibilitySettings Compatibility
        {
            get
            {
                if (_compatibility == null)
                {
                    _compatibility = new CompatibilitySettings(this);
                }
                return _compatibility;
            }
        }
        ExcelPackageSettings _settings=null;
        /// <summary>
        /// Package generic settings
        /// </summary>
        public ExcelPackageSettings Settings
        {
            get
            {
                if(_settings==null)
                {
                    _settings = new ExcelPackageSettings(this);
                }
                return _settings;
            }
        } 
#if !NET35
        static MemorySettings _memorySettings = null;
        /// <summary>
        /// Memmory settings for RecyclableMemoryStream handling
        /// </summary>
        public static MemorySettings MemorySettings
        {
            get
            {
                if(_memorySettings==null)
                {
                    _memorySettings = new MemorySettings();
                }
                return _memorySettings;
            }
        }
#endif
#region GetXmlFromUri
        /// <summary>
        /// Get the XmlDocument from an URI
        /// </summary>
        /// <param name="uri">The Uri to the part</param>
        /// <returns>The XmlDocument</returns>
        internal XmlDocument GetXmlFromUri(Uri uri)
		{
			XmlDocument xml = new XmlDocument();
			Packaging.ZipPackagePart part = _zipPackage.GetPart(uri);
            XmlHelper.LoadXmlSafe(xml, part.GetStream()); 
			return xml;
		}
        #endregion
        #region GetAsByteArray
        /// <summary>
        /// Saves and returns the Excel files as a bytearray.
        /// Note that the package is closed upon save
        /// </summary>
        /// <example>      
        /// Example how to return a document from a Webserver...
        /// <code> 
        ///  ExcelPackage package=new ExcelPackage();
        ///  /**** ... Create the document ****/
        ///  Byte[] bin = package.GetAsByteArray();
        ///  Response.ContentType = "Application/vnd.ms-Excel";
        ///  Response.AddHeader("content-disposition", "attachment;  filename=TheFile.xlsx");
        ///  Response.BinaryWrite(bin);
        /// </code>
        /// </example>
        /// <returns></returns>
        public byte[] GetAsByteArray()
        {
           return GetAsByteArray(true);
        }
        /// <summary>
        /// Saves and returns the Excel files as a bytearray
        /// Note that the package is closed upon save
        /// </summary>
        /// <example>      
        /// Example how to return a document from a Webserver...
        /// <code> 
        ///  ExcelPackage package=new ExcelPackage();
        ///  /**** ... Create the document ****/
        ///  Byte[] bin = package.GetAsByteArray();
        ///  Response.ContentType = "Application/vnd.ms-Excel";
        ///  Response.AddHeader("content-disposition", "attachment;  filename=TheFile.xlsx");
        ///  Response.BinaryWrite(bin);
        /// </code>
        /// </example>
        /// <param name="password">The password to encrypt the workbook with. 
        /// This parameter overrides the Encryption.Password.</param>
        /// <returns></returns>
        public byte[] GetAsByteArray(string password)
        {
            if (password != null)
            {
                Encryption.Password = password;
            }
            return GetAsByteArray(true);
        }
        internal byte[] GetAsByteArray(bool save)
        {
            CheckNotDisposed();
            if (save)
            {
                Workbook.Save();
                _zipPackage.Close();
                if(_stream is MemoryStream && _stream.Length>0)
                {
                    CloseStream();
                }
                _zipPackage.Save(_stream);
            }
            Byte[] byRet = new byte[Stream.Length];
            long pos = Stream.Position;            
            Stream.Seek(0, SeekOrigin.Begin);
            var r = Stream.Read(byRet, 0, (int)Stream.Length);

            //Encrypt Workbook?
            if (Encryption.IsEncrypted)
            {
                EncryptedPackageHandler eph=new EncryptedPackageHandler(this);
                using (var ms = eph.EncryptPackage(byRet, Encryption))
                {
                    byRet = ms.ToArray();
                }
            }

            Stream.Seek(pos, SeekOrigin.Begin);
            CloseStream();
            return byRet;
        }

        private void CheckNotDisposed()
        {
            if(_isDisposed)
            {
                throw (new ObjectDisposedException("ExcelPackage", "Package has been disposed"));
            }
        }
        #endregion
        /// <summary>
        /// Loads the specified package data from a stream.
        /// </summary>
        /// <param name="input">The input.</param>
        public void Load(Stream input)
        {
            Load(input, EPPlusMemoryManager.GetStream(), null);            
        }
        /// <summary>
        /// Loads the specified package data from a stream.
        /// </summary>
        /// <param name="input">The input.</param>
        /// <param name="Password">The password to decrypt the document</param>
        public void Load(Stream input, string Password)
        {
            Load(input, EPPlusMemoryManager.GetStream(), Password);
        }   
        /// <summary>
        /// 
        /// </summary>
        /// <param name="input"></param>    
        /// <param name="output"></param>
        /// <param name="Password"></param>
        private void Load(Stream input, Stream output, string Password)
        {
            ReleaseResources();
            _stream = output;
            if (input.CanSeek && input.Length == 0) // Template is blank, Construct new
            {
                ConstructNewFile(Password);
            }
            else
            {
                Stream ms = EPPlusMemoryManager.GetStream();
                StreamUtil.CopyStream(input, ref ms);
                if(CompoundDocument.IsCompoundDocument((MemoryStream)ms))
                {
                    EncryptedPackageHandler eph = new EncryptedPackageHandler(this);
                    Encryption.Password = Password;
                    var decrStream = eph.DecryptPackage((MemoryStream)ms, Encryption);
                    ms.Dispose();
                    ms = decrStream;
                }

                try
                {
                    //this._package = Package.Open(this._stream, FileMode.Open, FileAccess.ReadWrite);
                    _zipPackage = new Packaging.ZipPackage(ms);
                }
                catch (Exception ex)
                {
                    EncryptedPackageHandler eph = new EncryptedPackageHandler(this);
                    if (Password == null && CompoundDocument.IsCompoundDocument((MemoryStream)_stream))
                    {
                        throw new Exception("Cannot open the package. The package is an OLE compound document. If this is an encrypted package, please supply the password", ex);
                    }
                    else
                    {
                        throw;
                    }
                }
                finally
                {
				}
            }            
            //Clear the workbook so that it gets reinitialized next time
            this._workbook = null;
        }
        private void ReleaseResources()
        {
            //Release some resources:
            if (_zipPackage != null)
            {
                _zipPackage.Close();
                _zipPackage = null;
            }
            if (_stream != null)
            {
                _stream.Close();
                _stream.Dispose();
                _stream = null;
            }
            _isExternalStream = true;
            _isDisposed = false;
        }
#if (!NET35)
        ExcelSensibilityLabelCollection _sensibilityLabels = null;
        /// <summary>
        /// Sensibility labels meta data.
        /// <seealso cref="SensibilityLabelHandler"/>
        /// </summary>
        public ExcelSensibilityLabelCollection SensibilityLabels
        {
            get
            {

                if (_sensibilityLabels == null)
                {
                    _sensibilityLabels = new ExcelSensibilityLabelCollection(this);
                }
                return _sensibilityLabels;
            }
            internal set
            {
                _sensibilityLabels = value;
            }
        }
#endif
        internal int _worksheetAdd=0;
    }
}