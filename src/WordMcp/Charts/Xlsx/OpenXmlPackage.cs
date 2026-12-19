using System.IO.Compression;
using System.Xml.Linq;

namespace WordMcp.Charts;

/// <summary>zip 形式的 Open XML 包：按路径读部件和部件的关系。</summary>
internal abstract class OpenXmlPackage(ZipArchive zip) : IDisposable
{
    protected ZipArchive Zip { get; } = zip;

    public bool Has(string part) => Zip.GetEntry(part) != null;

    public byte[] Read(string part)
    {
        using var stream = Open(part);
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    public XDocument LoadXml(string part)
    {
        using var stream = Open(part);
        return Opc.Load(stream);
    }

    /// <summary>部件自己的关系（空字符串表示包本身的关系）；没有关系文件时为空。</summary>
    public List<Relationship> Relations(string part)
    {
        var path = Opc.RelsPath(part);
        return Has(path) ? Opc.ReadRelations(LoadXml(path)) : [];
    }

    public virtual void Dispose() => Zip.Dispose();

    private Stream Open(string part) =>
        (Zip.GetEntry(part) ?? throw new InvalidDataException($"{part} is missing from the package.")).Open();
}
