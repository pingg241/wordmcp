using XlChartType = Microsoft.Office.Core.XlChartType;

namespace WordMcp.Charts;

/// <summary>图表类型：工具参数里的名称、新式图表、XlChartType 之间的换算，以及每种类型用哪个模板。</summary>
internal static class ChartTypes
{
    public const string Description =
        "column, stackedColumn, stackedColumn100, bar, stackedBar, stackedBar100, line, lineMarkers, stackedLine, pie, doughnut, " +
        "area, stackedArea, scatter, scatterLines, scatterSmooth, radar, radarFilled, bubble (each series may give 'sizes'); " +
        "modern: waterfall (one series; 'totals' marks the total bars), funnel (one series), treemap and sunburst (categories are paths like 'Asia > China'), " +
        "histogram (one series of raw values, binned automatically), boxWhisker (raw values; optional categories group them), pareto (one series); " +
        "or any XlChartType name (e.g. 3DPie, ColumnClustered, Cylinder…).";

    private const int XlCombination = -4111;

    private static readonly Dictionary<string, XlChartType> Aliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["column"] = XlChartType.xlColumnClustered,
        ["stackedColumn"] = XlChartType.xlColumnStacked,
        ["stackedColumn100"] = XlChartType.xlColumnStacked100,
        ["bar"] = XlChartType.xlBarClustered,
        ["stackedBar"] = XlChartType.xlBarStacked,
        ["stackedBar100"] = XlChartType.xlBarStacked100,
        ["line"] = XlChartType.xlLine,
        ["lineMarkers"] = XlChartType.xlLineMarkers,
        ["stackedLine"] = XlChartType.xlLineStacked,
        ["pie"] = XlChartType.xlPie,
        ["doughnut"] = XlChartType.xlDoughnut,
        ["area"] = XlChartType.xlArea,
        ["stackedArea"] = XlChartType.xlAreaStacked,
        ["scatter"] = XlChartType.xlXYScatter,
        ["scatterLines"] = XlChartType.xlXYScatterLines,
        ["scatterSmooth"] = XlChartType.xlXYScatterSmooth,
        ["radar"] = XlChartType.xlRadar,
        ["radarFilled"] = XlChartType.xlRadarFilled,
        ["bubble"] = XlChartType.xlBubble,
    };

    // 新式图表的 ChartType 值（Office 2016 起），PIA 里没有对应的枚举名
    private static readonly Dictionary<string, int> ModernTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        ["treemap"] = 117, ["histogram"] = 118, ["waterfall"] = 119, ["sunburst"] = 120, ["boxWhisker"] = 121, ["pareto"] = 122, ["funnel"] = 123,
    };

    public static XlChartType Resolve(string name)
    {
        if (Aliases.TryGetValue(name, out var alias))
        {
            return alias;
        }

        if (ModernTypes.TryGetValue(name, out var modern))
        {
            return (XlChartType)modern;
        }

        if (Enum.TryParse<XlChartType>("xl" + name, ignoreCase: true, out var parsed) || Enum.TryParse(name, ignoreCase: true, out parsed))
        {
            return parsed;
        }

        throw new McpException($"Unknown chartType '{name}'. Use one of: {string.Join(", ", Aliases.Keys.Concat(ModernTypes.Keys))}.");
    }

    public static string Name(XlChartType type) =>
        Aliases.FirstOrDefault(kv => kv.Value == type).Key
        ?? ModernTypes.FirstOrDefault(kv => kv.Value == (int)type).Key
        ?? ((int)type == XlCombination ? "combo" : type.ToString().StartsWith("xl", StringComparison.Ordinal) ? type.ToString()[2..] : type.ToString());

    public static bool IsModern(XlChartType type) => ModernTypes.ContainsValue((int)type);

    /// <summary>
    /// 图表类型对应的模板。别名和新式图表各有自己的模板；其他 XlChartType（三维、圆柱等）用同一族的模板，
    /// 插入后再改成该类型（<paramref name="convertTo"/>）。曲面图、股价图没有模板，返回 null。
    /// </summary>
    public static string? Template(string name, out XlChartType? convertTo)
    {
        convertTo = null;
        if (ChartTemplates.Has(name))
        {
            return Aliases.Keys.Concat(ModernTypes.Keys).First(k => string.Equals(k, name, StringComparison.OrdinalIgnoreCase));
        }

        var type = Resolve(name);
        if (Aliases.FirstOrDefault(kv => kv.Value == type).Key is { } alias)
        {
            return alias;
        }

        convertTo = type;
        var enumName = type.ToString();
        string[] families = ["Pie", "Doughnut", "Bubble", "XYScatter", "Radar", "Area", "Line", "Bar", "Col", "Cylinder", "Cone", "Pyramid"];
        return families.FirstOrDefault(f => enumName.Contains(f, StringComparison.Ordinal)) switch
        {
            "Pie" => "pie",
            "Doughnut" => "doughnut",
            "Bubble" => "bubble",
            "XYScatter" => "scatter",
            "Radar" => "radar",
            "Area" => "area",
            "Line" => "line",
            "Bar" => "bar",
            "Col" or "Cylinder" or "Cone" or "Pyramid" => "column",
            _ => null,
        };
    }
}
