using System.Globalization;
using System.Text.RegularExpressions;

namespace WordMcp.Charts;

/// <summary>
/// 图表引用的单元格区域（Sheet1!$B$2:$B$5）。只认同一工作簿里单个连续区域的写法；
/// 多个区域、名称、整列引用、外部工作簿解析不了，返回 null。
/// </summary>
internal sealed partial record CellRange(string Sheet, int Column1, int Row1, int Column2, int Row2)
{
    public int Width => Column2 - Column1 + 1;

    public int Height => Row2 - Row1 + 1;

    public static CellRange? Parse(string? formula)
    {
        var match = formula == null ? null : Pattern().Match(formula.Trim());
        if (match is not { Success: true })
        {
            return null;
        }

        var sheet = match.Groups["quoted"].Success ? match.Groups["quoted"].Value.Replace("''", "'") : match.Groups["sheet"].Value;
        int column1 = ColumnNumber(match.Groups["c1"].Value), row1 = int.Parse(match.Groups["r1"].Value, CultureInfo.InvariantCulture);
        var column2 = match.Groups["c2"].Success ? ColumnNumber(match.Groups["c2"].Value) : column1;
        var row2 = match.Groups["r2"].Success ? int.Parse(match.Groups["r2"].Value, CultureInfo.InvariantCulture) : row1;
        return row1 < 1 || column2 < column1 || row2 < row1 ? null : new CellRange(sheet, column1, row1, column2, row2);
    }

    /// <summary>工作表里不带表名的区域（"A1:B6"、"B2"）；有空格分隔的多个区域时取第一个。</summary>
    public static CellRange? Parse(string sheet, string? reference) =>
        reference == null ? null : Parse($"'{sheet.Replace("'", "''")}'!{reference.Split(' ')[0]}") is { } range ? range with { Sheet = sheet } : null;

    /// <summary>不带表名和 $ 的写法（"A1:B6"），工作表、表格部件里的 ref 属性用。</summary>
    public string Reference => $"{Address(Column1, Row1)}:{Address(Column2, Row2)}";

    public bool Contains(int column, int row) => column >= Column1 && column <= Column2 && row >= Row1 && row <= Row2;

    /// <summary>同时包住两块区域的最小区域。</summary>
    public CellRange Union(CellRange other) => this with
    {
        Column1 = Math.Min(Column1, other.Column1), Row1 = Math.Min(Row1, other.Row1),
        Column2 = Math.Max(Column2, other.Column2), Row2 = Math.Max(Row2, other.Row2),
    };

    /// <summary>
    /// 数据沿列排（每列一个层级、每行一个数据点）还是沿行排。单格看不出方向，按 PowerPoint 的默认当作沿列。
    /// </summary>
    public bool IsVertical(int levels = 1) =>
        Width == levels ? true : Height == levels && Width > 1 ? false : Height >= Width;

    /// <summary>保持左上角和方向，改成 <paramref name="points"/> 个数据点、<paramref name="levels"/> 个层级。</summary>
    public CellRange Resize(int points, int levels, bool vertical) => vertical
        ? this with { Column2 = Column1 + levels - 1, Row2 = Row1 + Math.Max(points, 1) - 1 }
        : this with { Column2 = Column1 + Math.Max(points, 1) - 1, Row2 = Row1 + levels - 1 };

    /// <summary>只取最后一列（沿列排时）或最后一行：多级类别里最内层的那一级。</summary>
    public CellRange LastLine(bool vertical) => vertical ? this with { Column1 = Column2 } : this with { Row1 = Row2 };

    /// <summary>沿系列的方向挪：数据沿列排时往右，沿行排时往下。</summary>
    public CellRange Shift(int steps, bool vertical) => vertical
        ? this with { Column1 = Column1 + steps, Column2 = Column2 + steps }
        : this with { Row1 = Row1 + steps, Row2 = Row2 + steps };

    /// <summary>区域里第 <paramref name="line"/> 个层级、第 <paramref name="point"/> 个数据点的单元格。</summary>
    public (int Column, int Row) Cell(int line, int point, bool vertical) =>
        vertical ? (Column1 + line, Row1 + point) : (Column1 + point, Row1 + line);

    public override string ToString()
    {
        var sheet = SimpleSheetName().IsMatch(Sheet) ? Sheet : $"'{Sheet.Replace("'", "''")}'";
        var start = $"${ColumnName(Column1)}${Row1}";
        return Column1 == Column2 && Row1 == Row2 ? $"{sheet}!{start}" : $"{sheet}!{start}:${ColumnName(Column2)}${Row2}";
    }

    public static string Address(int column, int row) => ColumnName(column) + row.ToString(CultureInfo.InvariantCulture);

    /// <summary>1 → A，27 → AA。</summary>
    public static string ColumnName(int index)
    {
        var name = "";
        for (; index > 0; index = (index - 1) / 26)
        {
            name = (char)('A' + (index - 1) % 26) + name;
        }

        return name;
    }

    public static int ColumnNumber(string name) => name.ToUpperInvariant().Aggregate(0, (n, c) => n * 26 + c - 'A' + 1);

    /// <summary>单元格地址（"AB12"）里的列号。</summary>
    public static int ColumnOf(string address) => ColumnNumber(new string(address.TakeWhile(char.IsLetter).ToArray()));

    [GeneratedRegex(@"^(?:'(?<quoted>(?:[^']|'')+)'|(?<sheet>[^'!\[\]:,()]+))!\$?(?<c1>[A-Za-z]{1,3})\$?(?<r1>\d+)(?::\$?(?<c2>[A-Za-z]{1,3})\$?(?<r2>\d+))?$")]
    private static partial Regex Pattern();

    [GeneratedRegex(@"^[A-Za-z_][A-Za-z0-9_.]*$")]
    private static partial Regex SimpleSheetName();
}
