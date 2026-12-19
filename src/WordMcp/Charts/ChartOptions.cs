using System.Runtime.InteropServices;
using XlChartType = Microsoft.Office.Core.XlChartType;

namespace WordMcp.Charts;

/// <summary>图表上可以直接改的选项。null 表示不改。</summary>
internal sealed record ChartSettings
{
    public string? Title { get; init; }
    public string? Legend { get; init; }
    public bool? DataLabels { get; init; }
    public string? LabelFormat { get; init; }
    public bool? Gridlines { get; init; }
    public bool? ValueAxis { get; init; }
    public int? GapWidth { get; init; }
    public string? XAxisTitle { get; init; }
    public string? YAxisTitle { get; init; }
    public double? AxisMin { get; init; }
    public double? AxisMax { get; init; }
    public string? AxisFormat { get; init; }
    public double? FontSize { get; init; }
    public int? Style { get; init; }
    public IReadOnlyList<SeriesSpec>? Series { get; init; }
}

/// <summary>图表的标题、图例、数据标签、网格线、数值轴、系列的类型 / 坐标轴 / 颜色、坐标轴标题和字号：给了哪项改哪项。都不需要 Excel。</summary>
internal static class ChartOptions
{
    public const string LabelFormatDescription = "number format of the value labels, e.g. '0\"%\"' (89 → 89%), '0.0', '#,##0'; " +
        "\"percent\" (or \"percent:0.0%\") labels each pie/doughnut slice with its share of the total instead of the value.";

    public const string GridlinesDescription = "gridlines on or off (off also removes the vertical gridlines of scatter charts).";

    public const string ValueAxisDescription = "show or hide the value axis; hide it when value labels carry the numbers.";

    public const string GapWidthDescription = "bar/column charts: gap between bars as % of the bar width (default about 220); 40–80 gives solid bars.";

    /// <summary>数据标签的数字格式；"percent[:格式]" 改为显示占总数的百分比（饼图、圆环图）。</summary>
    private static void SetLabelFormat(Word.Series series, string format)
    {
        // 早期绑定的 DataLabels 接口上没有 ShowPercentage，走 IDispatch
        dynamic labels = series.DataLabels();
        if (format.StartsWith("percent", StringComparison.OrdinalIgnoreCase))
        {
            labels.ShowPercentage = true;
            labels.ShowValue = false;
            labels.NumberFormat = format.Length > 8 && format[7] == ':' ? format[8..] : "0%";
            return;
        }

        labels.NumberFormat = format;
    }

    public static void Apply(Word.Chart chart, ChartSettings e)
    {
        if (e.Style is { } style)
        {
            chart.ChartStyle = style;
        }

        if (e.Title != null)
        {
            SetTitle(chart, e.Title);
        }

        if (e.Legend != null)
        {
            var position = e.Legend.ToLowerInvariant() switch
            {
                "none" => (Word.XlLegendPosition?)null,
                "bottom" => Word.XlLegendPosition.xlLegendPositionBottom,
                "right" => Word.XlLegendPosition.xlLegendPositionRight,
                "top" => Word.XlLegendPosition.xlLegendPositionTop,
                "left" => Word.XlLegendPosition.xlLegendPositionLeft,
                _ => throw new McpException($"Invalid legend '{e.Legend}'. Use bottom, right, top, left or none."),
            };
            chart.HasLegend = position != null;
            if (position != null)
            {
                chart.Legend.Position = position.Value;
            }
        }

        var count = ((Word.SeriesCollection)chart.SeriesCollection()).Count;
        for (var i = 1; i <= count; i++)
        {
            var series = (Word.Series)chart.SeriesCollection(i);
            var spec = e.Series != null && i <= e.Series.Count ? e.Series[i - 1] : null;

            if (e.DataLabels is { } labels)
            {
                series.HasDataLabels = labels;
            }

            if (e.LabelFormat != null && series.HasDataLabels)
            {
                SetLabelFormat(series, e.LabelFormat);
            }

            if (spec?.Type != null)
            {
                series.ChartType = ChartTypes.Resolve(spec.Type);
            }

            if (spec?.SecondaryAxis == true)
            {
                series.AxisGroup = Word.XlAxisGroup.xlSecondary;
            }

            if (spec?.Color != null)
            {
                Paint(IsLineLike(series.ChartType) ? series.Format.Line.ForeColor : series.Format.Fill.ForeColor, spec.Color);
            }

            if (spec?.PointColors != null)
            {
                var points = (Word.Points)series.Points();
                for (var p = 0; p < spec.PointColors.Length && p < points.Count; p++)
                {
                    if (spec.PointColors[p] is { } color)
                    {
                        Paint(((Word.Point)series.Points(p + 1)).Format.Fill.ForeColor, color);
                    }
                }
            }
        }

        SetAxisTitle(chart, Word.XlAxisType.xlCategory, e.XAxisTitle);
        SetAxisTitle(chart, Word.XlAxisType.xlValue, e.YAxisTitle);

        if (e.Gridlines is { } gridlines)
        {
            ValueAxis(chart).HasMajorGridlines = gridlines;
            if (!gridlines)
            {
                // 散点图的 X 轴也是数值轴，竖向网格线一起去掉；没有类别轴的图表（饼图等）不用管
                Wd.Try(() => ((Word.Axis)chart.Axes(Word.XlAxisType.xlCategory)).HasMajorGridlines = false);
            }
        }

        if (e.GapWidth is { } gap)
        {
            SetGapWidth(chart, gap);
        }

        if (e.AxisMin is { } min)
        {
            ValueAxis(chart).MinimumScale = min;
        }

        if (e.AxisMax is { } max)
        {
            ValueAxis(chart).MaximumScale = max;
        }

        if (e.AxisFormat != null)
        {
            ValueAxis(chart).TickLabels.NumberFormat = e.AxisFormat;
        }

        if (e.ValueAxis is { } visible)
        {
            // 隐藏而不是删除：删除后再要显示得重建坐标轴，格式也会丢
            var axis = ValueAxis(chart);
            axis.TickLabelPosition = visible ? Word.XlTickLabelPosition.xlTickLabelPositionNextToAxis : Word.XlTickLabelPosition.xlTickLabelPositionNone;
            axis.Format.Line.Visible = visible ? MsoTriState.msoTrue : MsoTriState.msoFalse;
        }

        if (e.FontSize is { } size)
        {
            chart.ChartArea.Format.TextFrame2.TextRange.Font.Size = (float)size;
        }
    }

    /// <summary>设置标题；空字符串去掉标题。</summary>
    public static void SetTitle(Word.Chart chart, string title)
    {
        chart.HasTitle = title.Length > 0;
        if (title.Length > 0)
        {
            chart.ChartTitle.Text = title;
        }
    }

    /// <summary>颜色：主题色写成对主题的引用，其余按 RGB。</summary>
    public static void Paint(Word.ColorFormat format, string color)
    {
        if (Units.ThemeColor(color) is { } theme)
        {
            // 图表的颜色按 Office 的主题色编号（MsoThemeColorIndex），和 Word 的差一位：Word 的 Accent1=4 在图表里是 Light2（浅灰）
            format.ObjectThemeColor = (Word.WdThemeColorIndex)((int)theme switch
            {
                <= 11 => (int)theme + 1,
                12 => 14,
                14 => 16,
                var other => other,
            });
        }
        else
        {
            format.RGB = Units.Bgr(color);
        }
    }

    private static void SetAxisTitle(Word.Chart chart, Word.XlAxisType type, string? title)
    {
        if (title == null)
        {
            return;
        }

        try
        {
            var axis = (Word.Axis)chart.Axes(type);
            axis.HasTitle = title.Length > 0;
            if (axis.HasTitle)
            {
                axis.AxisTitle.Text = title;
            }
        }
        catch (COMException)
        {
            throw new McpException("This chart type has no axes to title.");
        }
    }

    private static void SetGapWidth(Word.Chart chart, int gap)
    {
        // Word 的图表组按接口（早期绑定）调 ChartGroups(i)、SeriesCollection(1) 会报"缺少必需参数"，走 IDispatch 就正常
        dynamic late = chart;
        int count = late.ChartGroups().Count;
        var bars = 0;
        for (var i = 1; i <= count; i++)
        {
            var group = late.ChartGroups(i);
            var type = ((XlChartType)(int)group.SeriesCollection(1).ChartType).ToString();
            if (type.StartsWith("xlBar", StringComparison.Ordinal) || type.StartsWith("xlColumn", StringComparison.Ordinal))
            {
                group.GapWidth = Math.Clamp(gap, 0, 500);
                bars++;
            }
        }

        if (bars == 0)
        {
            throw new McpException("gapWidth applies to bar and column charts only.");
        }
    }

    private static Word.Axis ValueAxis(Word.Chart chart)
    {
        try
        {
            return (Word.Axis)chart.Axes(Word.XlAxisType.xlValue);
        }
        catch (COMException)
        {
            throw new McpException("This chart type has no value axis.");
        }
    }

    // 折线、散点、雷达图的系列颜色在线条上，其余在填充上
    private static bool IsLineLike(XlChartType type)
    {
        var name = type.ToString();
        return name.StartsWith("xlLine", StringComparison.Ordinal) || name.StartsWith("xlXYScatter", StringComparison.Ordinal) ||
            type is XlChartType.xlRadar or XlChartType.xlRadarMarkers;
    }
}
