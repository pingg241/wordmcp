using System.IO.Compression;
using System.Xml.Linq;

namespace WordMcp.Charts.Xlsx;

/// <summary>在内存里改写的 xlsx 包（图表的嵌入工作簿）：找工作表、改部件、整理计算设置，改完用 <see cref="ToArray"/> 取出新的包。</summary>
internal sealed class XlsxPackage : OpenXmlPackage
{
    public static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private readonly MemoryStream _memory;
    private readonly string _bookPath;
    private readonly XDocument _book;

    public XlsxPackage(byte[] data)
        : this(Writable(data))
    {
    }

    private XlsxPackage(MemoryStream memory)
        : base(new ZipArchive(memory, ZipArchiveMode.Update, leaveOpen: true))
    {
        _memory = memory;
        _bookPath = Relations("").FirstOrDefault(r => r.Type.EndsWith("/officeDocument", StringComparison.Ordinal)) is { } main
            ? Opc.Resolve("", main.Target)
            : "xl/workbook.xml";
        _book = LoadXml(_bookPath);
    }

    /// <summary>按名称（不分大小写）找工作表；没有这张表时为 null。</summary>
    public Worksheet? Sheet(string name)
    {
        var id = _book.Descendants(S + "sheet").FirstOrDefault(s => string.Equals((string?)s.Attribute("name"), name, StringComparison.OrdinalIgnoreCase))
            ?.Attribute(Opc.R + "id")?.Value;
        return Relations(_bookPath).FirstOrDefault(r => r.Id == id) is { } relation && relation.Type.EndsWith("/worksheet", StringComparison.Ordinal)
            ? new Worksheet(this, name, Opc.Resolve(_bookPath, relation.Target))
            : null;
    }

    /// <summary>覆盖掉的公式还记在计算链里，Excel 打开时会报文件有问题；删掉计算链，打开时重建。</summary>
    public void RemoveCalcChain()
    {
        if (Relations(_bookPath).FirstOrDefault(r => r.Type.EndsWith("/calcChain", StringComparison.Ordinal)) is not { } chain)
        {
            return;
        }

        var chainPath = Opc.Resolve(_bookPath, chain.Target);
        Zip.GetEntry(chainPath)?.Delete();

        var relsPath = Opc.RelsPath(_bookPath);
        var rels = LoadXml(relsPath);
        rels.Root!.Elements(Opc.Rels + "Relationship").Where(r => (string?)r.Attribute("Id") == chain.Id).Remove();
        Save(relsPath, rels);

        var types = LoadXml("[Content_Types].xml");
        types.Root!.Elements(Opc.Types + "Override")
            .Where(o => string.Equals((string?)o.Attribute("PartName"), "/" + chainPath, StringComparison.OrdinalIgnoreCase)).Remove();
        Save("[Content_Types].xml", types);
    }

    /// <summary>设成打开时整体重算，依赖改过的单元格的公式随之更新。</summary>
    public void RecalculateOnLoad()
    {
        var root = _book.Root!;
        var calc = root.Element(S + "calcPr");
        if (calc == null)
        {
            calc = new XElement(S + "calcPr");
            var anchor = new[] { "definedNames", "externalReferences", "functionGroups", "sheets" }.Select(n => root.Element(S + n)).FirstOrDefault(e => e != null);
            if (anchor != null)
            {
                anchor.AddAfterSelf(calc);
            }
            else
            {
                root.Add(calc);
            }
        }

        calc.SetAttributeValue("fullCalcOnLoad", "1");
        Save(_bookPath, _book);
    }

    public void Save(string part, XDocument xml)
    {
        Zip.GetEntry(part)?.Delete();
        using var stream = Zip.CreateEntry(part, CompressionLevel.Fastest).Open();
        stream.Write(Opc.ToBytes(xml));
    }

    /// <summary>改好的包。之后不能再改。</summary>
    public byte[] ToArray()
    {
        Zip.Dispose();
        return _memory.ToArray();
    }

    public override void Dispose()
    {
        base.Dispose();
        _memory.Dispose();
    }

    // 改写时包会变大，要用可扩展的流（new MemoryStream(data) 的大小是固定的）
    private static MemoryStream Writable(byte[] data)
    {
        var memory = new MemoryStream();
        memory.Write(data);
        return memory;
    }
}
