using System.Xml.Linq;

namespace WordMcp.Charts.Xlsx;

/// <summary>
/// 工作表上的一张表格（PowerPoint 插入图表时建的"表1"之类）：数据区和列名。
/// 标题行的单元格就是列名，两边要保持一致，所以改标题单元格时同步改列名。
/// </summary>
internal sealed class SheetTable
{
    private static readonly XNamespace S = XlsxPackage.S;

    private readonly string _path;
    private readonly XDocument _xml;

    private SheetTable(string path, XDocument xml, CellRange area)
    {
        _path = path;
        _xml = xml;
        Area = area;
    }

    public CellRange Area { get; private set; }

    /// <summary>每个列名都不为空且互不相同（Excel 打不开不满足的表格）。</summary>
    public bool HasValidNames
    {
        get
        {
            var names = Columns.Select(c => (string?)c.Attribute("name") ?? "").ToList();
            return names.All(n => n.Length > 0) && names.Distinct(StringComparer.OrdinalIgnoreCase).Count() == names.Count;
        }
    }

    private XElement Root => _xml.Root!;

    private IEnumerable<XElement> Columns => Root.Element(S + "tableColumns")!.Elements(S + "tableColumn");

    public static SheetTable? Load(OpenXmlPackage package, string path, string sheet)
    {
        var xml = package.LoadXml(path);
        return CellRange.Parse(sheet, (string?)xml.Root!.Attribute("ref")) is { } area ? new SheetTable(path, xml, area) : null;
    }

    /// <summary>这一格是表格标题行（列名）里的一格。</summary>
    public bool IsHeader(int column, int row) =>
        (string?)Root.Attribute("headerRowCount") != "0" && row == Area.Row1 && Area.Contains(column, row);

    /// <summary>
    /// 改成新的数据区：列数变了就增删末尾的列（新列的名字随后由写入的标题单元格给出），自动筛选范围一起改。
    /// 带汇总行的表格不动。要删的列带计算公式时改不了，返回 false。
    /// </summary>
    public bool Resize(CellRange area)
    {
        if ((int?)Root.Attribute("totalsRowCount") > 0)
        {
            return true;
        }

        var columns = Root.Element(S + "tableColumns")!;
        var list = columns.Elements(S + "tableColumn").ToList();
        foreach (var extra in list.Skip(area.Width))
        {
            // 计算列、汇总公式这类列删了会丢东西
            if (extra.HasElements)
            {
                return false;
            }

            extra.Remove();
        }

        var nextId = list.Select(c => (int?)c.Attribute("id") ?? 0).DefaultIfEmpty(0).Max() + 1;
        for (var i = list.Count; i < area.Width; i++)
        {
            columns.Add(new XElement(S + "tableColumn", new XAttribute("id", nextId++), new XAttribute("name", "")));
        }

        columns.SetAttributeValue("count", area.Width);
        Root.SetAttributeValue("ref", area.Reference);
        Root.Element(S + "autoFilter")?.SetAttributeValue("ref", area.Reference);
        Area = area;
        return true;
    }

    /// <summary>标题单元格写入新值后同步列名。列名不能为空：新值不是非空文字时返回 false。</summary>
    public bool Rename(int column, object? value)
    {
        if (Columns.ElementAtOrDefault(column - Area.Column1) is not { } tableColumn)
        {
            return true;
        }

        if (value is not string { Length: > 0 } name)
        {
            return false;
        }

        tableColumn.SetAttributeValue("name", name);
        return true;
    }

    public void Save(XlsxPackage package) => package.Save(_path, _xml);
}
