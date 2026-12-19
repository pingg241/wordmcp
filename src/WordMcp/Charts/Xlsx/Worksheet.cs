using System.Globalization;
using System.Xml.Linq;

namespace WordMcp.Charts.Xlsx;

/// <summary>一张工作表：按地址找或新建单元格、写值，连同表上的表格一起保存。</summary>
internal sealed class Worksheet
{
    private static readonly XNamespace S = XlsxPackage.S;

    private readonly XlsxPackage _package;
    private readonly string _name;
    private readonly string _path;
    private readonly XDocument _xml;
    private readonly XElement _data;
    private readonly List<(int Column, int Row)> _written = [];

    public Worksheet(XlsxPackage package, string name, string path)
    {
        _package = package;
        _name = name;
        _path = path;
        _xml = package.LoadXml(path);
        _data = _xml.Root!.Element(S + "sheetData")!;
        Tables = package.Relations(path).Where(r => r.Type.EndsWith("/table", StringComparison.Ordinal))
            .Select(r => SheetTable.Load(package, Opc.Resolve(path, r.Target), name)).OfType<SheetTable>().ToList();
    }

    public List<SheetTable> Tables { get; }

    /// <summary>写入时删掉了被覆盖的普通公式（之后要删计算链）。</summary>
    public bool FormulaRemoved { get; private set; }

    /// <summary>每一行、每个单元格都写明了地址；省略地址的工作表按位置推算，不按地址改。</summary>
    public bool HasAddresses =>
        _data.Elements(S + "row").All(r => r.Attribute("r") != null) && _data.Descendants(S + "c").All(c => c.Attribute("r") != null);

    /// <summary>共享公式、数组公式、模拟运算表覆盖的区域：改其中一格会破坏整组公式。</summary>
    public List<CellRange> FormulaAreas() =>
        _data.Descendants(S + "f").Select(f => CellRange.Parse(_name, (string?)f.Attribute("ref"))).OfType<CellRange>().ToList();

    /// <summary>
    /// 写一个单元格（double、string 或 null 表示清空）。新建的单元格沿用 <paramref name="styleFrom"/> 那一格的格式；
    /// 原有的普通公式被值覆盖。单元格属于共享公式或数组公式时不写，返回 false。
    /// </summary>
    public bool Write(int column, int row, object? value, (int Column, int Row) styleFrom)
    {
        var cell = Cell(column, row, styleFrom);
        if (cell.Element(S + "f") is { } formula)
        {
            if (formula.Attribute("t") != null)
            {
                return false;
            }

            formula.Remove();
            FormulaRemoved = true;
        }

        SetValue(cell, value);
        _written.Add((column, row));
        return true;
    }

    public void Save()
    {
        foreach (var table in Tables)
        {
            table.Save(_package);
        }

        ExtendDimension();
        _package.Save(_path, _xml);
    }

    private XElement Cell(int column, int row, (int Column, int Row) styleFrom)
    {
        var rowElement = Row(row);
        if (rowElement == null)
        {
            rowElement = new XElement(S + "row", new XAttribute("r", row));
            var next = _data.Elements(S + "row").FirstOrDefault(r => (int)r.Attribute("r")! > row);
            if (next != null)
            {
                next.AddBeforeSelf(rowElement);
            }
            else
            {
                _data.Add(rowElement);
            }
        }

        // spans 只是提示，加了单元格之后可能不对，去掉让 Excel 自己算
        rowElement.Attribute("spans")?.Remove();
        var address = CellRange.Address(column, row);
        var cell = rowElement.Elements(S + "c").FirstOrDefault(c => (string)c.Attribute("r")! == address);
        if (cell != null)
        {
            return cell;
        }

        cell = new XElement(S + "c", new XAttribute("r", address));
        var style = styleFrom.Column < 1 || styleFrom.Row < 1 ? null
            : Row(styleFrom.Row)?.Elements(S + "c").FirstOrDefault(c => (string)c.Attribute("r")! == CellRange.Address(styleFrom.Column, styleFrom.Row))
                ?.Attribute("s")?.Value;
        if (style != null)
        {
            cell.SetAttributeValue("s", style);
        }

        var after = rowElement.Elements(S + "c").FirstOrDefault(c => CellRange.ColumnOf((string)c.Attribute("r")!) > column);
        if (after != null)
        {
            after.AddBeforeSelf(cell);
        }
        else
        {
            rowElement.Add(cell);
        }

        return cell;
    }

    private XElement? Row(int row) => _data.Elements(S + "row").FirstOrDefault(r => (int)r.Attribute("r")! == row);

    private static void SetValue(XElement cell, object? value)
    {
        foreach (var name in new[] { "t", "vm", "cm" })
        {
            cell.Attribute(name)?.Remove();
        }

        cell.Elements(S + "v").Remove();
        cell.Elements(S + "is").Remove();
        switch (value)
        {
            case double number:
                cell.AddFirst(new XElement(S + "v", number.ToString("R", CultureInfo.InvariantCulture)));
                break;
            case string text:
                cell.SetAttributeValue("t", "inlineStr");
                var t = new XElement(S + "t", text);
                if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1])))
                {
                    t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                }

                cell.AddFirst(new XElement(S + "is", t));
                break;
        }
    }

    // 工作表的 dimension 要包住新写的单元格
    private void ExtendDimension()
    {
        var dimension = _xml.Root!.Element(S + "dimension");
        if (CellRange.Parse("", (string?)dimension?.Attribute("ref")) is not { } area || _written.Count == 0)
        {
            return;
        }

        foreach (var (column, row) in _written)
        {
            area = area.Union(new CellRange("", column, row, column, row));
        }

        dimension!.SetAttributeValue("ref", area.Reference);
    }
}
