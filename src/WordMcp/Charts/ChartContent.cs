using System.Globalization;

namespace WordMcp.Charts;

/// <summary>图表数据：类别（散点图、气泡图里是 x 值）和系列。</summary>
internal sealed record ChartContent(string[] Categories, List<SeriesSpec> Series)
{
    public int PointCount => Math.Max(Categories.Length, Series.Count == 0 ? 0 : Series.Max(s => s.Values.Length));

    public string Category(int index) =>
        index < Categories.Length ? Categories[index] : (index + 1).ToString(CultureInfo.InvariantCulture);
}

public sealed class SeriesSpec
{
    public required string Name { get; init; }

    [Description("One value per category; null for a gap.")]
    public required double?[] Values { get; init; }

    [Description("Chart type for this series only (combo charts), e.g. 'line'.")]
    public string? Type { get; init; }

    [Description("Plot on a secondary value axis.")]
    public bool? SecondaryAxis { get; init; }

    [Description("Series color: " + Tools.Params.Color)]
    public string? Color { get; init; }

    [Description("Colors of single points (bars, slices…), one per value; null keeps the series color. E.g. highlight one bar and gray the rest.")]
    public string?[]? PointColors { get; init; }

    [Description("bubble: bubble sizes, one per point (default 1).")]
    public double?[]? Sizes { get; init; }
}
