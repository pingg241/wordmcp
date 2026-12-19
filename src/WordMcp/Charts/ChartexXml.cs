using System.Globalization;
using System.Xml.Linq;

namespace WordMcp.Charts;

/// <summary>
/// 新式图表（瀑布图、漏斗图、树状图、旭日图、直方图、箱形图、排列图）的 XML。数据都在 cx:chartData 的缓存里，
/// 每个系列一组 cx:data；外观由样式部件决定，系列本身几乎不带格式。
/// 树状图、旭日图的类别是层级路径，用 " > " 分隔（"亚洲 > 中国"）。
/// </summary>
internal static class ChartexXml
{
    public static readonly XNamespace Cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    public const string LevelSeparator = ">";

    public static XDocument Create(string template, ChartContent data, string[]? totals)
    {
        var chart = ChartTemplates.Chart(template);
        SetData(chart, data, totals ?? []);

        // 模板的标题没有文字，会显示"图表标题"占位；需要标题时由 chartTitle 设置
        chart.Root!.Element(Cx + "chart")!.Element(Cx + "title")?.Remove();
        return chart;
    }

    /// <summary>
    /// 新式图表的选项直接写在 XML 里（Word 的对象模型看不到新式图表）：标题（空串去掉）、图例位置（none 去掉）、数值标签。
    /// </summary>
    public static void SetOptions(XDocument chart, string? title, string? legend, bool? dataLabels)
    {
        var element = chart.Root!.Element(Cx + "chart")!;
        if (title != null)
        {
            element.Element(Cx + "title")?.Remove();
            if (title.Length > 0)
            {
                element.AddFirst(new XElement(Cx + "title", new XAttribute("pos", "t"), new XAttribute("align", "ctr"), new XAttribute("overlay", 0),
                    new XElement(Cx + "tx", new XElement(Cx + "txData", new XElement(Cx + "v", title)))));
            }
        }

        if (legend != null)
        {
            element.Element(Cx + "legend")?.Remove();
            var position = legend.ToLowerInvariant() switch
            {
                "none" => null,
                "top" => "t",
                "bottom" => "b",
                "left" => "l",
                "right" => "r",
                _ => throw new McpException($"Invalid legend '{legend}'. Use bottom, right, top, left or none."),
            };
            if (position != null)
            {
                element.Add(new XElement(Cx + "legend", new XAttribute("pos", position), new XAttribute("align", "ctr"), new XAttribute("overlay", 0)));
            }
        }

        if (dataLabels is { } show)
        {
            foreach (var series in DataSeries(chart))
            {
                series.Element(Cx + "dataLabels")?.Remove();
                if (show)
                {
                    var labels = new XElement(Cx + "dataLabels", new XElement(Cx + "visibility",
                        new XAttribute("seriesName", 0), new XAttribute("categoryName", 0), new XAttribute("value", 1)));
                    // 架构顺序：tx、spPr、dataPt… 之后，dataId 之前
                    if (series.Element(Cx + "dataId") is { } dataId)
                    {
                        dataId.AddBeforeSelf(labels);
                    }
                    else
                    {
                        series.Add(labels);
                    }
                }
            }
        }
    }

    public static string? Title(XDocument chart) =>
        (string?)chart.Root!.Element(Cx + "chart")?.Element(Cx + "title")?.Descendants(Cx + "v").FirstOrDefault();

    /// <summary>图表类型，取自第一个系列的 layoutId（直方图和排列图都是 clusteredColumn，按布局属性区分）。</summary>
    public static string Kind(XDocument chart)
    {
        var series = DataSeries(chart).FirstOrDefault();
        var layout = (string?)series?.Attribute("layoutId") ?? "";
        return layout == "clusteredColumn"
            ? series!.Element(Cx + "layoutPr")?.Element(Cx + "aggregation") != null ? "pareto" : "histogram"
            : layout;
    }

    /// <summary>
    /// 换数据。<paramref name="totals"/> 是瀑布图里作为汇总柱的类别名；null 表示保留现有的汇总设置。
    /// 原有的单元格引用保持起点、按新的点数伸缩，新增系列的值引用接在前一个系列旁边（有嵌入工作簿时由 <see cref="ChartWorkbook"/> 写回）；
    /// 没有工作簿时（<paramref name="hasWorkbook"/> 为 false）去掉对工作簿的引用。
    /// </summary>
    public static void SetData(XDocument chart, ChartContent data, string[]? totals, bool hasWorkbook = false)
    {
        var kind = Kind(chart);
        if (data.Series.Count == 0)
        {
            throw new McpException("A chart needs at least one series.");
        }

        if (kind is "waterfall" or "funnel" or "pareto" or "histogram" && data.Series.Count > 1)
        {
            throw new McpException($"A {kind} chart shows one series; got {data.Series.Count}.");
        }

        var chartData = chart.Root!.Element(Cx + "chartData")!;
        var series = DataSeries(chart).ToList();
        var oldData = chartData.Elements(Cx + "data").ToList();
        var references = series.Select(s => oldData.FirstOrDefault(d => (string?)d.Attribute("id") == (string?)s.Element(Cx + "dataId")?.Attribute("val"))).ToList();
        chartData.Elements(Cx + "data").Remove();
        if (!hasWorkbook)
        {
            chartData.Element(Cx + "externalData")?.Remove();
        }

        var points = data.PointCount;
        for (var i = 0; i < data.Series.Count; i++)
        {
            var basis = i < references.Count ? references[i] : references.LastOrDefault();
            var shift = Math.Max(0, i - (references.Count - 1));
            var dims = Dimensions(kind, data, i, points).ToList();
            foreach (var dim in dims)
            {
                AddFormula(dim, basis, dim.Name.LocalName == "numDim" ? shift : 0);
            }

            chartData.Add(new XElement(Cx + "data", new XAttribute("id", i), dims));
        }

        foreach (var extra in series.Skip(data.Series.Count))
        {
            extra.Remove();
        }

        var existing = Math.Min(series.Count, data.Series.Count);
        series = series.Take(data.Series.Count).ToList();
        while (series.Count < data.Series.Count)
        {
            var clone = new XElement(series[^1]);
            clone.SetAttributeValue("uniqueId", $"{{{Guid.NewGuid().ToString("D").ToUpperInvariant()}}}");
            series[^1].AddAfterSelf(clone);
            series.Add(clone);
        }

        for (var i = 0; i < series.Count; i++)
        {
            // 系列名引用的单元格保留（新增的系列挪到前一个旁边）
            var nameFormula = series[i].Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "f");
            if (nameFormula != null && i >= existing && CellRange.Parse(nameFormula.Value) is { } nameRange)
            {
                nameFormula.Value = nameRange.Shift(i - existing + 1, vertical: true).ToString();
            }

            series[i].Element(Cx + "tx")?.Remove();
            series[i].AddFirst(new XElement(Cx + "tx", new XElement(Cx + "txData", nameFormula, new XElement(Cx + "v", data.Series[i].Name))));
            series[i].Element(Cx + "dataId")!.SetAttributeValue("val", i);
            series[i].Elements(Cx + "dataPt").Where(p => (int?)p.Attribute("idx") >= points).Remove();
        }

        if (kind == "waterfall")
        {
            SetTotals(series[0], data, totals, points);
        }
    }

    public static ChartContent ReadData(XDocument chart)
    {
        var data = chart.Root!.Element(Cx + "chartData")!.Elements(Cx + "data").ToList();
        var series = DataSeries(chart).ToList();
        var categories = data.FirstOrDefault()?.Element(Cx + "strDim") is { } dim ? Paths(dim) : [];
        return new ChartContent(categories, series.Select(s =>
        {
            var id = (string?)s.Element(Cx + "dataId")?.Attribute("val");
            var values = data.FirstOrDefault(d => (string?)d.Attribute("id") == id)?.Element(Cx + "numDim");
            return new SeriesSpec
            {
                Name = (string?)s.Element(Cx + "tx")?.Descendants(Cx + "v").FirstOrDefault() ?? "",
                Values = values == null ? [] : Level(values.Elements(Cx + "lvl").First())
                    .Select(t => double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : (double?)null).ToArray(),
            };
        }).ToList());
    }

    /// <summary>瀑布图里作为汇总柱的类别名。</summary>
    public static string[] Totals(XDocument chart)
    {
        var data = ReadData(chart);
        return DataSeries(chart).FirstOrDefault()?.Element(Cx + "layoutPr")?.Element(Cx + "subtotals")?.Elements(Cx + "idx")
            .Select(i => (int)i.Attribute("val")!).Where(i => i < data.Categories.Length).Select(i => data.Categories[i]).ToArray() ?? [];
    }

    /// <summary>
    /// 每个系列里引用单元格的数据（系列名和各个数据维度）和缓存里的值，<see cref="ChartWorkbook"/> 比较改前改后的差别写回工作簿。
    /// </summary>
    public static List<ChartReference> References(XDocument chart)
    {
        var references = new List<ChartReference>();
        var data = chart.Root!.Element(Cx + "chartData")?.Elements(Cx + "data").ToList() ?? [];
        foreach (var series in DataSeries(chart))
        {
            if (series.Element(Cx + "tx")?.Element(Cx + "txData") is { } name && name.Element(Cx + "f") is { } nameFormula)
            {
                references.Add(new ChartReference(nameFormula.Value, [[(string?)name.Element(Cx + "v") ?? ""]]));
            }

            var id = (string?)series.Element(Cx + "dataId")!.Attribute("val");
            foreach (var dim in data.FirstOrDefault(d => (string?)d.Attribute("id") == id)?.Elements() ?? [])
            {
                if (dim.Element(Cx + "f") is { } formula)
                {
                    var numeric = dim.Name.LocalName == "numDim";
                    references.Add(new ChartReference(formula.Value,
                        dim.Elements(Cx + "lvl").Reverse().Select(l => Points(l).Select(p => ChartReference.Value(p, numeric)).ToArray()).ToList()));
                }
            }
        }

        return references;
    }

    // 带 dataId 的才是数据系列；排列图的累计折线由柱形系列派生，没有自己的数据
    private static IEnumerable<XElement> DataSeries(XDocument chart) =>
        chart.Root!.Descendants(Cx + "series").Where(s => s.Element(Cx + "dataId") != null);

    private static IEnumerable<XElement> Dimensions(string kind, ChartContent data, int index, int points)
    {
        var values = data.Series[index].Values;
        var numbers = Enumerable.Range(0, points).Select(p => p < values.Length ? values[p] : null).ToArray();
        switch (kind)
        {
            case "histogram":
                yield return NumDim("val", numbers);
                break;
            case "treemap" or "sunburst":
                yield return HierarchyDim(data, points);
                yield return NumDim("size", numbers);
                break;
            case "boxWhisker":
                // 箱形图的类别可选：给了就按类别分组，否则所有值是一组
                if (data.Categories.Length > 0)
                {
                    yield return StrDim([Enumerable.Range(0, points).Select(data.Category).ToArray()]);
                }

                yield return NumDim("val", numbers);
                break;
            default:
                yield return StrDim([Enumerable.Range(0, points).Select(data.Category).ToArray()]);
                yield return NumDim("val", numbers);
                break;
        }
    }

    /// <summary>给新的数据维度带上原来同类维度的引用：保持起点和方向，按新的点数和层级数伸缩，新增系列挪开 <paramref name="shift"/> 步。</summary>
    private static void AddFormula(XElement dim, XElement? basis, int shift)
    {
        var old = basis?.Elements(dim.Name).FirstOrDefault(d => (string?)d.Attribute("type") == (string?)dim.Attribute("type"));
        if (old?.Element(Cx + "f") is not { } formula)
        {
            return;
        }

        var levels = dim.Elements(Cx + "lvl").Count();
        var points = (int?)dim.Element(Cx + "lvl")?.Attribute("ptCount") ?? 0;
        var value = formula.Value;
        if (CellRange.Parse(value) is { } range)
        {
            var vertical = range.IsVertical(old.Elements(Cx + "lvl").Count());
            value = range.Resize(points, levels, vertical).Shift(shift, vertical).ToString();
        }

        dim.AddFirst(new XElement(Cx + "f", formula.Attributes(), value));
    }

    // 层级类别：最外层在前的路径 → cx:lvl 由叶子到根排列；较浅的路径在更深的层级上留空
    private static XElement HierarchyDim(ChartContent data, int points)
    {
        var paths = Enumerable.Range(0, points)
            .Select(p => data.Category(p).Split(LevelSeparator).Select(s => s.Trim()).ToArray()).ToList();
        var depth = paths.Max(p => p.Length);
        var levels = Enumerable.Range(0, depth).Reverse()
            .Select(level => paths.Select(p => level < p.Length ? p[level] : "").ToArray()).ToList();
        return StrDim(levels);
    }

    private static XElement StrDim(List<string[]> levels) =>
        new(Cx + "strDim", new XAttribute("type", "cat"), levels.Select(texts =>
            new XElement(Cx + "lvl", new XAttribute("ptCount", texts.Length),
                texts.Select((t, i) => (t, i)).Where(p => p.t.Length > 0).Select(p => new XElement(Cx + "pt", new XAttribute("idx", p.i), p.t)))));

    private static XElement NumDim(string type, double?[] values) =>
        new(Cx + "numDim", new XAttribute("type", type),
            new XElement(Cx + "lvl", new XAttribute("ptCount", values.Length), new XAttribute("formatCode", "General"),
                values.Select((v, i) => (v, i)).Where(p => p.v.HasValue).Select(p =>
                    new XElement(Cx + "pt", new XAttribute("idx", p.i), p.v!.Value.ToString("R", CultureInfo.InvariantCulture)))));

    private static void SetTotals(XElement series, ChartContent data, string[]? totals, int points)
    {
        var layout = series.Element(Cx + "layoutPr");
        var subtotals = layout?.Element(Cx + "subtotals");
        var indexes = totals == null
            ? subtotals?.Elements(Cx + "idx").Select(i => (int)i.Attribute("val")!).Where(i => i < points).ToList() ?? []
            : totals.Select(t => Array.FindIndex(data.Categories, c => string.Equals(c, t, StringComparison.Ordinal)))
                .Select((index, i) => index >= 0 ? index : throw new McpException($"totals[{i}] '{totals[i]}' is not one of the categories."))
                .Distinct().Order().ToList();
        subtotals?.Remove();
        if (indexes.Count == 0)
        {
            return;
        }

        if (layout == null)
        {
            layout = new XElement(Cx + "layoutPr");
            series.Element(Cx + "dataId")!.AddAfterSelf(layout);
        }

        layout.Add(new XElement(Cx + "subtotals", indexes.Select(i => new XElement(Cx + "idx", new XAttribute("val", i)))));
    }

    private static string[] Paths(XElement dim)
    {
        var levels = dim.Elements(Cx + "lvl").Select(Level).Reverse().ToList();
        var count = levels.Count == 0 ? 0 : levels.Max(l => l.Length);
        return Enumerable.Range(0, count)
            .Select(p => string.Join($" {LevelSeparator} ", levels.Select(l => p < l.Length ? l[p] : "").Where(t => t.Length > 0))).ToArray();
    }

    private static string[] Level(XElement level) => Points(level).Select(t => t ?? "").ToArray();

    // 一级数据里各点的值，没有的点为 null
    private static string?[] Points(XElement level)
    {
        var values = new string?[(int?)level.Attribute("ptCount") ?? 0];
        foreach (var point in level.Elements(Cx + "pt"))
        {
            var index = (int?)point.Attribute("idx") ?? 0;
            if (index < values.Length)
            {
                values[index] = point.Value;
            }
        }

        return values;
    }
}
