using System.Xml.Linq;

namespace WordMcp.Charts;

internal sealed record Relationship(string Id, string Type, string Target, bool External);

/// <summary>Open XML 包的公共约定：常用命名空间、部件路径的换算、关系文件的读写。</summary>
internal static class Opc
{
    public static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace Rels = "http://schemas.openxmlformats.org/package/2006/relationships";
    public static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";
    public const string RelsContentType = "application/vnd.openxmlformats-package.relationships+xml";

    /// <summary>保留空白：只有一个空格的文字段（a:t）也是内容，默认加载会把它丢掉。</summary>
    public static XDocument Load(Stream stream) => XDocument.Load(stream, LoadOptions.PreserveWhitespace);

    public static byte[] ToBytes(XDocument xml)
    {
        xml.Declaration ??= new XDeclaration("1.0", "UTF-8", "yes");
        using var memory = new MemoryStream();
        xml.Save(memory, SaveOptions.DisableFormatting);
        return memory.ToArray();
    }

    public static List<Relationship> ReadRelations(XDocument rels) =>
        rels.Root!.Elements(Rels + "Relationship").Select(e => new Relationship(
            (string)e.Attribute("Id")!, (string)e.Attribute("Type")!, (string)e.Attribute("Target")!,
            (string?)e.Attribute("TargetMode") == "External")).ToList();

    public static XDocument RelationsXml(IEnumerable<Relationship> relations) =>
        new(new XElement(Rels + "Relationships", relations.Select(r => new XElement(Rels + "Relationship",
            new XAttribute("Id", r.Id), new XAttribute("Type", r.Type), new XAttribute("Target", r.Target),
            r.External ? new XAttribute("TargetMode", "External") : null))));

    /// <summary>关系目标（相对于 <paramref name="fromPart"/> 所在目录）→ 包内路径。包本身的关系用空字符串作 <paramref name="fromPart"/>。</summary>
    public static string Resolve(string fromPart, string target)
    {
        if (target.StartsWith('/'))
        {
            return target[1..];
        }

        var parts = new List<string>(fromPart.Split('/')[..^1]);
        foreach (var segment in target.Split('/'))
        {
            if (segment == "..")
            {
                parts.RemoveAt(parts.Count - 1);
            }
            else if (segment is not ("." or ""))
            {
                parts.Add(segment);
            }
        }

        return string.Join("/", parts);
    }

    /// <summary>部件的关系文件；空字符串（包本身）→ _rels/.rels。</summary>
    public static string RelsPath(string part)
    {
        var slash = part.LastIndexOf('/');
        return $"{part[..(slash + 1)]}_rels/{part[(slash + 1)..]}.rels";
    }

    public static string Extension(string part) => Path.GetExtension(part).TrimStart('.').ToLowerInvariant();
}
