using System.Globalization;
using System.Xml.Linq;

namespace WordMcp.Charts;

/// <summary>
/// 图表里引用单元格的一项数据（系列名、类别、值……）：引用和图表缓存里的值。多级类别每级一行，最外层在前；
/// 数值缓存里的值是 double，文字缓存里的是 string，缓存里没有的点为 null。
/// </summary>
internal sealed record ChartReference(string Formula, IReadOnlyList<object?[]> Lines)
{
    public int Points => Math.Max(Lines.Count == 0 ? 0 : Lines.Max(l => l.Length), 1);

    /// <summary>图表（普通图表或新式图表）里全部带引用的数据。</summary>
    public static List<ChartReference> Read(XDocument chart) =>
        chart.Root!.Name.Namespace == ChartexXml.Cx ? ChartexXml.References(chart) : ChartXml.References(chart);

    public static object? Value(string? text, bool numeric) =>
        numeric ? double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : null : text;

    public bool SameAs(ChartReference other) =>
        Formula == other.Formula && Lines.Count == other.Lines.Count && Lines.Zip(other.Lines).All(p => p.First.SequenceEqual(p.Second));

    /// <summary>区域的大小正好放下这些值。</summary>
    public bool Fits(CellRange range) => range.Width * range.Height == Lines.Count * Points;

    /// <summary>
    /// 每个值和它在 <paramref name="range"/> 里的单元格。<c>Before</c> 是数据方向上的前一格：前一个数据点，
    /// 第一个点则是区域外紧挨着的那一格（前一个系列的同一位置）。
    /// </summary>
    public IEnumerable<(int Column, int Row, object? Value, (int Column, int Row) Before)> Cells(CellRange range)
    {
        var vertical = range.IsVertical(Lines.Count);
        for (var line = 0; line < Lines.Count; line++)
        {
            for (var point = 0; point < Points; point++)
            {
                var (column, row) = range.Cell(line, point, vertical);
                var before = point > 0 ? range.Cell(line, point - 1, vertical) : vertical ? (column - 1, row) : (column, row - 1);
                yield return (column, row, point < Lines[line].Length ? Lines[line][point] : null, before);
            }
        }
    }
}
