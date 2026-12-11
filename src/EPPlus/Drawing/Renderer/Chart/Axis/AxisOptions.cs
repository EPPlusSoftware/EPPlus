using EPPlus.DrawingRenderer.RenderItems;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml.Drawing.Chart;
using System.Drawing;

internal class AxisOptions
{
    public double? LockedMin { get; set; }
    public double? LockedMax { get; set; }
    public double? LockedInterval { get; set; }
    public eTimeUnit? LockedIntervalUnit { get; set; }
    public bool AddPadding { get; set; } = false;
    public ExcelChartAxisStandard Axis { get; set; }
    public bool IsStacked100 { get; set; }
    public RenderItem ChartSize { get; set; }
    public string NumberFormat { get; set; }
    public bool IsMulti { get; internal set; }
    /// <summary>
    /// Length added to the plot area when the automatic major unit is calculated, in points.
    /// Excel picks the value axis unit before it makes room for the extra rows of a multi-level category axis.
    /// </summary>
    public double ExtraLength { get; set; }
}