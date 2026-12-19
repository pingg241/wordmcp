using System.Globalization;
using System.Xml.Linq;

namespace WordMcp.Charts;

/// <summary>
/// 普通图表的 XML。新建时以 PowerPoint 原生图表为模板，只换数据；修改已有图表的数据时改写它自己的 XML，
/// 系列和数据点的格式原样保留，新增的系列沿用最后一个系列的格式，按图表的配色规则换颜色。
/// 只改调用方给出的部分：没给类别时每个系列原有的类别（散点图里各自的 x 值）不动，没给系列时系列名、值、气泡大小不动。
/// 引用地址跟着数据走：原有的引用保持起点、按新的点数伸缩，新增的系列接在前一个系列旁边。
/// 有嵌入工作簿时由 <see cref="ChartWorkbook"/> 把变了的数据写进这些单元格；没有工作簿时，用户第一次"编辑数据"PowerPoint 会按缓存重建一份。
/// </summary>
internal static class ChartXml
{
    public static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace A = Opc.A;
    private const string Sheet = "Sheet1";

    // 不随系列变化的中性色（饼图扇区的白色边框等）
    private static readonly HashSet<string> NeutralColors = ["lt1", "lt2", "dk1", "dk2", "bg1", "bg2", "tx1", "tx2", "phClr"];

    public static XDocument Create(string template, ChartContent data)
    {
        var chart = ChartTemplates.Chart(template);
        SetData(chart, Enumerable.Range(0, data.PointCount).Select(data.Category).ToArray(), data.Series,
            Palette.Parse(ChartTemplates.Colors(template)), hasWorkbook: false);
        return chart;
    }

    /// <summary>
    /// 改写图表数据。<paramref name="categories"/>、<paramref name="series"/> 为 null 的部分保持原样。
    /// 没有嵌入工作簿时（<paramref name="hasWorkbook"/> 为 false）同时去掉对工作簿的引用。
    /// </summary>
    public static void SetData(XDocument chart, string[]? categories, IReadOnlyList<SeriesSpec>? series, Palette palette, bool hasWorkbook)
    {
        var plotArea = PlotArea(chart);
        var existing = Series(plotArea).ToList();
        if (existing.Count == 0)
        {
            throw new McpException("The chart has no series to take the formatting from.");
        }

        if (series is { Count: 0 })
        {
            throw new McpException("A chart needs at least one series.");
        }

        var count = series?.Count ?? existing.Count;
        foreach (var extra in existing.Skip(count))
        {
            extra.Remove();
        }

        RemoveEmptyGroups(plotArea);

        var list = existing.Take(count).ToList();
        while (list.Count < count)
        {
            var clone = new XElement(list[^1]);
            list[^1].AddAfterSelf(clone);
            list.Add(clone);
            Recolor(clone.Element(C + "spPr"), palette.Color(list.Count - 1));
            Recolor(clone.Element(C + "marker")?.Element(C + "spPr"), palette.Color(list.Count - 1));
            NewUniqueId(clone);
            ShiftReferences(clone);
        }

        for (var i = 0; i < list.Count; i++)
        {
            var ser = list[i];
            var spec = series?[i];
            var group = ser.Parent!;
            ser.Element(C + "idx")!.SetAttributeValue("val", i);
            ser.Element(C + "order")!.SetAttributeValue("val", i);
            var bubble = group.Name.LocalName == "bubbleChart";
            var xy = bubble || group.Name.LocalName == "scatterChart";
            var catName = xy ? "xVal" : "cat";
            var valName = xy ? "yVal" : "val";
            var valueColumn = bubble ? 2 + 2 * i : 2 + i;

            var currentCategories = Texts(ser.Element(C + catName));
            var currentValues = Numbers(ser.Element(C + valName));
            var points = categories != null
                ? spec == null ? categories.Length : Math.Max(categories.Length, spec.Values.Length)
                : Math.Max(currentCategories.Length, spec?.Values.Length ?? currentValues.Length);

            if (spec != null)
            {
                SetName(ser, spec.Name, hasWorkbook ? null : $"{Sheet}!${CellRange.ColumnName(valueColumn)}$1");
            }

            if (categories != null || points != currentCategories.Length)
            {
                var source = categories ?? currentCategories;
                var texts = Enumerable.Range(0, points)
                    .Select(p => p < source.Length ? source[p] : (p + 1).ToString(CultureInfo.InvariantCulture)).ToArray();
                SetCategories(ser, catName, texts, xy, hasWorkbook ? null : Range(1, points));
            }

            if (spec != null || points != currentValues.Length)
            {
                var values = spec?.Values ?? currentValues;
                SetNumbers(ser, valName, Enumerable.Range(0, points).Select(p => p < values.Length ? values[p] : null).ToArray(),
                    hasWorkbook ? null : Range(valueColumn, points), after: [C + catName]);
            }

            if (bubble)
            {
                var currentSizes = Numbers(ser.Element(C + "bubbleSize"));
                if (spec?.Sizes != null || points != currentSizes.Length)
                {
                    var sizes = spec?.Sizes ?? currentSizes;
                    SetNumbers(ser, "bubbleSize", Enumerable.Range(0, points).Select(p => p < sizes.Length ? sizes[p] : 1).ToArray(),
                        hasWorkbook ? null : Range(valueColumn + 1, points), after: [C + "yVal"]);
                }
            }

            FitPoints(ser, points, palette, IsTrue(group.Element(C + "varyColors")));
        }

        // 没有工作簿就只用缓存，不留指向工作簿的引用
        if (!hasWorkbook)
        {
            chart.Root!.Element(C + "externalData")?.Remove();
        }
    }

    /// <summary>读出图表缓存里的数据（换图表类型时按新类型重新生成用）。</summary>
    public static ChartContent ReadData(XDocument chart)
    {
        var series = Series(PlotArea(chart)).ToList();
        var first = series.FirstOrDefault();
        var categories = first == null ? [] : Texts(first.Element(C + "cat") ?? first.Element(C + "xVal"));
        return new ChartContent(categories, series.Select(s => new SeriesSpec
        {
            Name = Name(s),
            Values = Numbers(s.Element(C + "val") ?? s.Element(C + "yVal")),
            Sizes = s.Element(C + "bubbleSize") is { } sizes ? Numbers(sizes) : null,
        }).ToList());
    }

    /// <summary>
    /// 每个系列里引用单元格的数据（系列名、类别、值、气泡大小）和缓存里的值，<see cref="ChartWorkbook"/> 比较改前改后的差别写回工作簿。
    /// </summary>
    public static List<ChartReference> References(XDocument chart)
    {
        var references = new List<ChartReference>();
        foreach (var ser in Series(PlotArea(chart)))
        {
            foreach (var name in new[] { "tx", "cat", "val", "xVal", "yVal", "bubbleSize" })
            {
                var element = ser.Element(C + name);
                if (element?.Descendants(C + "f").FirstOrDefault() is not { } formula)
                {
                    continue;
                }

                IReadOnlyList<object?[]> lines = element.Element(C + "multiLvlStrRef")?.Element(C + "multiLvlStrCache") is { } multi
                    ? multi.Elements(C + "lvl").Reverse().Select(l => Values(Points(l, Count(multi)), numeric: false)).ToList()
                    : [Values(Points(element.Descendants().FirstOrDefault(e => e.Name.LocalName is "strCache" or "numCache")), element.Descendants(C + "numCache").Any())];
                references.Add(new ChartReference(formula.Value, lines));
            }
        }

        return references;
    }

    private static XElement PlotArea(XDocument chart) => chart.Root!.Element(C + "chart")!.Element(C + "plotArea")!;

    private static IEnumerable<XElement> Series(XElement plotArea) => Groups(plotArea).SelectMany(g => g.Elements(C + "ser"));

    private static IEnumerable<XElement> Groups(XElement plotArea) =>
        plotArea.Elements().Where(e => e.Name.Namespace == C && e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal));

    // 组合图删掉一个图表组的全部系列后，连同只属于它的坐标轴一起删掉
    private static void RemoveEmptyGroups(XElement plotArea)
    {
        foreach (var group in Groups(plotArea).Where(g => !g.Elements(C + "ser").Any()).ToList())
        {
            if (Groups(plotArea).Count() == 1)
            {
                break;
            }

            group.Remove();
        }

        var used = Groups(plotArea).SelectMany(g => g.Elements(C + "axId")).Select(a => (string?)a.Attribute("val")).ToHashSet();
        foreach (var axis in plotArea.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).ToList())
        {
            if (!used.Contains((string?)axis.Element(C + "axId")?.Attribute("val")))
            {
                axis.Remove();
            }
        }
    }

    // 系列名可能引用单元格（tx/strRef），也可能直接写在图表里（tx/v）
    private static string Name(XElement ser) =>
        ser.Element(C + "tx") is { } tx ? (string?)tx.Element(C + "v") ?? Texts(tx).FirstOrDefault() ?? "" : "";

    /// <summary>直接写在图表里的系列名照旧直接写；引用单元格的沿用原来的单元格，原来没有名字时用 <paramref name="fallback"/>（null 表示直接写）。</summary>
    private static void SetName(XElement ser, string name, string? fallback)
    {
        var tx = ser.Element(C + "tx");
        if (tx?.Element(C + "v") is { } literal)
        {
            literal.Value = name;
            return;
        }

        var formula = (string?)tx?.Descendants(C + "f").FirstOrDefault() ?? fallback;
        Put(ser, new XElement(C + "tx", formula == null ? new XElement(C + "v", name) : StrRef(formula, [name])), after: [C + "order"]);
    }

    /// <summary>
    /// 写类别（散点图里是 x 值）。散点图的 x 值、原来就是数字的类别（日期轴）在新值也都是数字时写成数字，保留数字格式；
    /// 原来是多级类别时改成单级，引用取最内一级。
    /// </summary>
    private static void SetCategories(XElement ser, string name, string[] texts, bool xy, string? fallback)
    {
        var old = ser.Element(C + name);
        var numericBefore = old?.Element(C + "numRef") != null || old?.Element(C + "numLit") != null;
        var numeric = (xy || numericBefore) && texts.All(t => double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out _));
        var format = numericBefore ? (string?)old!.Descendants(C + "formatCode").FirstOrDefault() : null;
        var levels = old?.Element(C + "multiLvlStrRef")?.Element(C + "multiLvlStrCache")?.Elements(C + "lvl").Count();
        var formula = Formula(old, texts.Length, fallback, levels);
        var content = numeric
            ? NumData(formula, texts.Select(t => (double?)double.Parse(t, NumberStyles.Float, CultureInfo.InvariantCulture)).ToArray(), format)
            : StrData(formula, texts);
        Put(ser, new XElement(C + name, content), after: BeforeData, before: AfterData);
    }

    private static void SetNumbers(XElement ser, string name, double?[] values, string? fallback, XName[] after)
    {
        var old = ser.Element(C + name);
        var format = (string?)old?.Descendants(C + "formatCode").FirstOrDefault();
        Put(ser, new XElement(C + name, NumData(Formula(old, values.Length, fallback), values, format)),
            after: [.. BeforeData, .. after], before: AfterData.SkipWhile(n => n != C + name).Skip(1).ToArray());
    }

    // 各类系列（c:ser）里数据元素前后可能出现的元素，按架构顺序
    private static readonly XName[] BeforeData =
    [
        C + "order", C + "tx", C + "spPr", C + "invertIfNegative", C + "pictureOptions", C + "marker", C + "explosion",
        C + "dPt", C + "dLbls", C + "trendline", C + "errBars",
    ];

    private static readonly XName[] AfterData = [C + "val", C + "yVal", C + "bubbleSize", C + "smooth", C + "shape", C + "bubble3D", C + "extLst"];

    /// <summary>
    /// 新的引用：原来直接写在图表里的仍直接写（null）；原来有引用的保持起点和方向、按点数伸缩；原来没有的用 <paramref name="fallback"/>。
    /// </summary>
    private static string? Formula(XElement? old, int points, string? fallback, int? levels = null)
    {
        if (old?.Elements().Any(e => e.Name.LocalName is "strLit" or "numLit") == true)
        {
            return null;
        }

        var formula = (string?)old?.Descendants(C + "f").FirstOrDefault();
        if (formula == null)
        {
            return fallback;
        }

        if (CellRange.Parse(formula) is not { } range)
        {
            return formula;
        }

        var vertical = range.IsVertical(levels ?? 1);
        return (levels > 1 ? range.LastLine(vertical) : range).Resize(points, 1, vertical).ToString();
    }

    // 克隆出的系列先沿用前一个系列的引用；系列名和值挪到它旁边（气泡图每个系列占 y 值和大小两列），类别（x 值）共用
    private static void ShiftReferences(XElement clone)
    {
        var bubble = clone.Parent!.Name.LocalName == "bubbleChart";
        var values = CellRange.Parse((string?)(clone.Element(C + "val") ?? clone.Element(C + "yVal"))?.Descendants(C + "f").FirstOrDefault());
        var vertical = values?.IsVertical() ?? true;
        foreach (var name in new[] { "tx", "val", "yVal", "bubbleSize" })
        {
            if (clone.Element(C + name)?.Descendants(C + "f").FirstOrDefault() is { } f && CellRange.Parse(f.Value) is { } range)
            {
                f.Value = range.Shift(bubble ? 2 : 1, vertical).ToString();
            }
        }
    }

    // 数据点个数变了：删掉多余点的格式和标签；逐点着色的图表（饼图）给新增的点按配色补上颜色
    private static void FitPoints(XElement ser, int points, Palette palette, bool varyColors)
    {
        foreach (var point in ser.Elements(C + "dPt").Where(p => Index(p) >= points).ToList())
        {
            point.Remove();
        }

        foreach (var label in ser.Element(C + "dLbls")?.Elements(C + "dLbl").Where(l => Index(l) >= points).ToList() ?? [])
        {
            label.Remove();
        }

        var formatted = ser.Elements(C + "dPt").ToList();
        if (!varyColors || formatted.Count == 0)
        {
            return;
        }

        for (var p = 0; p < points; p++)
        {
            if (formatted.Any(d => Index(d) == p))
            {
                continue;
            }

            var clone = new XElement(formatted[^1]);
            clone.Element(C + "idx")!.SetAttributeValue("val", p);
            Recolor(clone.Element(C + "spPr"), palette.Color(p));
            formatted[^1].AddAfterSelf(clone);
            formatted.Add(clone);
        }
    }

    // 把形状属性里的颜色（填充、线条）换成配色里的第 n 个颜色；白色边框这类中性色不动
    private static void Recolor(XElement? spPr, XElement color)
    {
        foreach (var fill in spPr?.Descendants(A + "solidFill").ToList() ?? [])
        {
            if (fill.Elements().FirstOrDefault() is { } current && !(current.Name == A + "schemeClr" && NeutralColors.Contains((string?)current.Attribute("val") ?? "")))
            {
                current.ReplaceWith(new XElement(color));
            }
        }
    }

    private static void NewUniqueId(XElement ser)
    {
        foreach (var id in ser.Descendants().Where(e => e.Name.LocalName == "uniqueId"))
        {
            id.SetAttributeValue("val", $"{{{Guid.NewGuid().ToString("D").ToUpperInvariant()}}}");
        }
    }

    /// <summary>替换系列里的一个数据元素；没有时按架构顺序插到指定元素之后或之前。</summary>
    private static void Put(XElement ser, XElement value, XName[]? after = null, XName[]? before = null)
    {
        if (ser.Element(value.Name) is { } current)
        {
            current.ReplaceWith(value);
        }
        else if (after?.Select(n => ser.Elements(n).LastOrDefault()).LastOrDefault(e => e != null) is { } anchor)
        {
            anchor.AddAfterSelf(value);
        }
        else if (before?.Select(ser.Element).FirstOrDefault(e => e != null) is { } next)
        {
            next.AddBeforeSelf(value);
        }
        else
        {
            ser.Add(value);
        }
    }

    private static XElement StrRef(string formula, IReadOnlyList<string> texts) =>
        new(C + "strRef", new XElement(C + "f", formula), StrPoints(C + "strCache", texts));

    // 没有引用时直接写在图表里（strLit / numLit）
    private static XElement StrData(string? formula, IReadOnlyList<string> texts) =>
        formula == null ? StrPoints(C + "strLit", texts) : StrRef(formula, texts);

    private static XElement NumData(string? formula, double?[] values, string? formatCode) =>
        formula == null
            ? NumPoints(C + "numLit", values, formatCode)
            : new XElement(C + "numRef", new XElement(C + "f", formula), NumPoints(C + "numCache", values, formatCode));

    private static XElement StrPoints(XName name, IReadOnlyList<string> texts) =>
        new(name, new XElement(C + "ptCount", new XAttribute("val", texts.Count)),
            texts.Select((t, i) => new XElement(C + "pt", new XAttribute("idx", i), new XElement(C + "v", t))));

    private static XElement NumPoints(XName name, double?[] values, string? formatCode) =>
        new(name, new XElement(C + "formatCode", formatCode ?? "General"),
            new XElement(C + "ptCount", new XAttribute("val", values.Length)),
            values.Select((v, i) => (v, i)).Where(p => p.v.HasValue).Select(p =>
                new XElement(C + "pt", new XAttribute("idx", p.i), new XElement(C + "v", p.v!.Value.ToString("R", CultureInfo.InvariantCulture)))));

    private static string Range(int column, int points) => $"{Sheet}!${CellRange.ColumnName(column)}$2:${CellRange.ColumnName(column)}${points + 1}";

    // 缓存里的文字；多级类别取最内一级
    private static string[] Texts(XElement? element)
    {
        var cache = element?.Descendants().FirstOrDefault(e => e.Name.LocalName is "strCache" or "numCache" or "strLit" or "numLit" or "multiLvlStrCache");
        var leaf = cache?.Name.LocalName == "multiLvlStrCache" ? cache.Element(C + "lvl") : cache;
        return Points(leaf, Count(cache)).Select(t => t ?? "").ToArray();
    }

    private static double?[] Numbers(XElement? element) =>
        Texts(element).Select(t => double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : (double?)null).ToArray();

    /// <summary>缓存（或多级类别的一级）里各点的值，没有的点为 null。点数取 <paramref name="count"/>，没给时取缓存自己的 ptCount。</summary>
    private static string?[] Points(XElement? cache, int? count = null)
    {
        var points = cache?.Elements(C + "pt").ToList() ?? [];
        var values = new string?[count ?? Count(cache) ?? points.Count];
        foreach (var point in points.Where(p => Index(p) < values.Length))
        {
            values[Index(point)] = (string?)point.Element(C + "v") ?? "";
        }

        return values;
    }

    private static int? Count(XElement? cache) => (int?)cache?.Element(C + "ptCount")?.Attribute("val");

    private static object?[] Values(string?[] points, bool numeric) => points.Select(p => ChartReference.Value(p, numeric)).ToArray();

    private static int Index(XElement element) => (int?)element.Element(C + "idx")?.Attribute("val") ?? (int?)element.Attribute("idx") ?? 0;

    private static bool IsTrue(XElement? flag) => (string?)flag?.Attribute("val") is "1" or "true";
}
