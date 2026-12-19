using System.Xml;
using System.Xml.Linq;
using WordMcp.Charts.Xlsx;

namespace WordMcp.Charts;

/// <summary>
/// 图表的嵌入工作簿（"编辑数据"打开的那份）。改图表数据时只改图表引用的、内容变了的单元格，
/// 其余工作表、公式、格式原样保留；改不了时返回 null，由调用方决定退路，不悄悄丢掉工作簿。
/// <list type="bullet">
/// <item>PowerPoint 插入的图表，数据区是一张表格（"表1"）：系列名在标题行，改名时同步表格的列名；表格正好是原来的数据区时随数据伸缩。</item>
/// <item>普通公式被新值覆盖（这正是调用方要求的），工作簿打开时整体重算，依赖它的公式随之更新。</item>
/// <item>改不了的情况：要写的单元格属于共享公式、数组公式或模拟运算表，表格列名会重复或为空，或者引用解析不了。</item>
/// <item>不再被引用的旧数据（删掉的系列、少了的数据点）留在原处不清除，和在 PowerPoint 里删系列时一样。</item>
/// </list>
/// </summary>
internal static class ChartWorkbook
{
    /// <summary>图表的嵌入工作簿部件；没有工作簿时为 null。链接到外部文件的图表直接报错：数据应在那个文件里改。</summary>
    public static string? Find(WordMcp.OpenXml.FlatOpc package, string chartPart, XDocument chart)
    {
        var id = chart.Root!.Descendants().FirstOrDefault(e => e.Name.LocalName == "externalData")?.Attribute(Opc.R + "id")?.Value;
        var relation = id == null ? null : package.RelationshipById(chartPart, id);
        if (relation == null)
        {
            return null;
        }

        return relation.External
            ? throw new McpException($"This chart is linked to the workbook {relation.Target}; change the data in that workbook.")
            : relation.Target;
    }

    /// <summary>按改数据前后的图表 XML 改工作簿（xlsx 包）。改不了时返回 null，<paramref name="problem"/> 说明原因。</summary>
    public static byte[]? Patch(byte[] workbook, XDocument before, XDocument after, out string? problem)
    {
        problem = null;
        var old = ChartReference.Read(before);
        var now = ChartReference.Read(after);
        var writes = new List<(CellRange Range, ChartReference Data)>();
        foreach (var reference in now)
        {
            // 原样留着的数据，以及克隆出的系列共用的类别：单元格里已经是这些值
            if (old.Any(reference.SameAs))
            {
                continue;
            }

            if (CellRange.Parse(reference.Formula) is not { } range)
            {
                problem = $"the chart refers to '{reference.Formula}', which is not a plain cell range";
                return null;
            }

            writes.Add((range, reference));
        }

        if (writes.Count == 0)
        {
            return workbook;
        }

        try
        {
            using var package = new XlsxPackage(workbook);
            problem = Apply(package, writes, old, Areas(now));
            return problem == null ? package.ToArray() : null;
        }
        catch (Exception ex) when (ex is InvalidDataException or XmlException or IOException or FormatException or KeyNotFoundException)
        {
            problem = $"the workbook could not be read ({ex.Message})";
            return null;
        }
    }

    /// <summary>写入；成功返回 null，否则返回改不了的原因。</summary>
    private static string? Apply(XlsxPackage package, List<(CellRange Range, ChartReference Data)> writes, List<ChartReference> old,
        Dictionary<string, CellRange> newAreas)
    {
        var current = Values(old);
        var oldAreas = Areas(old);
        var formulasRemoved = false;
        foreach (var group in writes.GroupBy(w => w.Range.Sheet, StringComparer.OrdinalIgnoreCase))
        {
            if (package.Sheet(group.Key) is not { } sheet)
            {
                return $"the workbook has no worksheet named '{group.Key}'";
            }

            if (!sheet.HasAddresses)
            {
                return "the worksheet has rows or cells without addresses";
            }

            // 表格正好是原来的数据区（PowerPoint 插入图表时建的那张）：跟着新的数据区伸缩
            if (oldAreas.TryGetValue(group.Key, out var before) && newAreas.TryGetValue(group.Key, out var area))
            {
                foreach (var table in sheet.Tables.Where(t => t.Area == before))
                {
                    if (!table.Resize(area))
                    {
                        return "a table column that would be removed has a calculated formula";
                    }
                }
            }

            var locked = sheet.FormulaAreas();
            foreach (var (range, data) in group)
            {
                if (!data.Fits(range))
                {
                    return $"{range} does not match the size of its data";
                }

                foreach (var (column, row, value, styleFrom) in data.Cells(range))
                {
                    var address = CellRange.Address(column, row);
                    if (locked.Any(l => l.Contains(column, row)))
                    {
                        return $"{address} is part of a shared or array formula";
                    }

                    // 值没变的单元格不写，里面的公式也就原样保留
                    if (current.TryGetValue((group.Key.ToUpperInvariant(), column, row), out var unchanged) && Equals(unchanged, value))
                    {
                        continue;
                    }

                    if (sheet.Tables.FirstOrDefault(t => t.IsHeader(column, row)) is { } table && !table.Rename(column, value))
                    {
                        return $"{address} is a table header and the new name is empty";
                    }

                    // 新建的单元格沿用前一个数据点（或前一个系列同一位置）的格式
                    if (!sheet.Write(column, row, value, styleFrom))
                    {
                        return $"{address} is part of a shared or array formula";
                    }
                }
            }

            if (!sheet.Tables.All(t => t.HasValidNames))
            {
                return "the data table would get an empty or duplicate column name (two series with the same name)";
            }

            sheet.Save();
            formulasRemoved |= sheet.FormulaRemoved;
        }

        if (formulasRemoved)
        {
            package.RemoveCalcChain();
        }

        package.RecalculateOnLoad();
        return null;
    }

    // 改之前图表缓存里每个被引用单元格的值（工作表名不分大小写）
    private static Dictionary<(string Sheet, int Column, int Row), object?> Values(IEnumerable<ChartReference> references)
    {
        var values = new Dictionary<(string, int, int), object?>();
        foreach (var reference in references)
        {
            if (CellRange.Parse(reference.Formula) is not { } range || !reference.Fits(range))
            {
                continue;
            }

            foreach (var (column, row, value, _) in reference.Cells(range))
            {
                values[(range.Sheet.ToUpperInvariant(), column, row)] = value;
            }
        }

        return values;
    }

    // 每张工作表上图表引用的数据所占的整块区域
    private static Dictionary<string, CellRange> Areas(IEnumerable<ChartReference> references)
    {
        var areas = new Dictionary<string, CellRange>(StringComparer.OrdinalIgnoreCase);
        foreach (var range in references.Select(r => CellRange.Parse(r.Formula)).OfType<CellRange>())
        {
            areas[range.Sheet] = areas.TryGetValue(range.Sheet, out var area) ? area.Union(range) : range;
        }

        return areas;
    }
}
