using System.Xml.Linq;

namespace WordMcp.OpenXml;

/// <summary>
/// Flat OPC 包（pkg:package）：Range.WordOpenXML 读出、Range.InsertXML 接受的单文件格式。
/// 每个部件是 XML（pkg:xmlData）或 base64 的二进制（pkg:binaryData），关系部件同样是普通的 XML 部件。
/// </summary>
internal sealed class FlatOpc
{
    public const string DocumentPart = "/word/document.xml";

    private readonly Dictionary<string, Part> _parts = new(StringComparer.OrdinalIgnoreCase);

    public sealed class Part(string name, string contentType)
    {
        public string Name { get; } = name;
        public string ContentType { get; } = contentType;
        public XDocument? Xml { get; set; }
        public byte[]? Binary { get; set; }
    }

    public sealed record Relationship(string Id, string Type, string Target, bool External);

    public IEnumerable<Part> Parts => _parts.Values;

    public static FlatOpc Parse(string xml)
    {
        var package = new FlatOpc();
        var root = XDocument.Parse(xml).Root ?? throw new McpException("Word returned an empty XML package.");
        foreach (var element in root.Elements(Ns.Pkg + "part"))
        {
            var part = new Part((string)element.Attribute(Ns.Pkg + "name")!, (string?)element.Attribute(Ns.Pkg + "contentType") ?? "");
            if (element.Element(Ns.Pkg + "xmlData")?.Elements().FirstOrDefault() is { } data)
            {
                part.Xml = new XDocument(data);
            }
            else if (element.Element(Ns.Pkg + "binaryData") is { } binary)
            {
                part.Binary = Convert.FromBase64String(binary.Value);
            }

            package._parts[part.Name] = part;
        }

        return package;
    }

    public XDocument? Xml(string name) => _parts.TryGetValue(name, out var part) ? part.Xml : null;

    public byte[]? Binary(string name) => _parts.TryGetValue(name, out var part) ? part.Binary : null;

    public bool Has(string name) => _parts.ContainsKey(name);

    public void AddXml(string name, string contentType, XDocument xml) => _parts[name] = new Part(name, contentType) { Xml = xml };

    public void AddBinary(string name, string contentType, byte[] data) => _parts[name] = new Part(name, contentType) { Binary = data };

    public void Remove(string name) => _parts.Remove(name);

    /// <summary>部件的关系，目标解析成包内的绝对路径（外部链接原样保留）。</summary>
    public List<Relationship> Relationships(string partName)
    {
        var rels = Xml(RelsName(partName));
        if (rels?.Root == null)
        {
            return [];
        }

        var folder = partName[..(partName.LastIndexOf('/') + 1)];
        return rels.Root.Elements(Ns.Rel + "Relationship").Select(r =>
        {
            var external = (string?)r.Attribute("TargetMode") == "External";
            var target = (string)r.Attribute("Target")!;
            return new Relationship((string)r.Attribute("Id")!, (string)r.Attribute("Type")!, external ? target : Resolve(folder, target), external);
        }).ToList();
    }

    /// <summary>按关系 id 取目标；找不到为 null。</summary>
    public Relationship? RelationshipById(string partName, string id) => Relationships(partName).FirstOrDefault(r => r.Id == id);

    /// <summary>主文档关系里某种类型的目标部件名（styles、numbering、footnotes……）。</summary>
    public string? Related(string type, string partName = DocumentPart) =>
        Relationships(partName).FirstOrDefault(r => r.Type == type && !r.External)?.Target;

    public static string RelsName(string partName)
    {
        var slash = partName.LastIndexOf('/');
        return $"{partName[..(slash + 1)]}_rels/{partName[(slash + 1)..]}.rels";
    }

    private static string Resolve(string folder, string target)
    {
        if (target.StartsWith('/'))
        {
            return target;
        }

        var segments = new List<string>(folder.Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var segment in target.Split('/'))
        {
            if (segment == "..")
            {
                if (segments.Count > 0)
                {
                    segments.RemoveAt(segments.Count - 1);
                }
            }
            else if (segment != ".")
            {
                segments.Add(segment);
            }
        }

        return "/" + string.Join('/', segments);
    }

    public string ToXml()
    {
        var root = new XElement(Ns.Pkg + "package", new XAttribute(XNamespace.Xmlns + "pkg", Ns.Pkg.NamespaceName));
        foreach (var part in _parts.Values)
        {
            var element = new XElement(Ns.Pkg + "part",
                new XAttribute(Ns.Pkg + "name", part.Name),
                new XAttribute(Ns.Pkg + "contentType", part.ContentType));
            if (part.Xml?.Root != null)
            {
                element.Add(new XElement(Ns.Pkg + "xmlData", part.Xml.Root));
            }
            else if (part.Binary != null)
            {
                element.Add(new XAttribute(Ns.Pkg + "compression", "store"));
                element.Add(new XElement(Ns.Pkg + "binaryData", Convert.ToBase64String(part.Binary)));
            }

            root.Add(element);
        }

        return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"),
            new XProcessingInstruction("mso-application", "progid=\"Word.Document\""), root).ToString(SaveOptions.DisableFormatting);
    }
}
