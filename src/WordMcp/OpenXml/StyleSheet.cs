using System.Globalization;
using System.Xml.Linq;

namespace WordMcp.OpenXml;

/// <summary>
/// styles.xml 的只读视图。内置样式在 XML 里的 w:name 是英文规范名（heading 1、Title……），与界面语言无关；
/// 样式 id 却随语言而变（中文版的标题 1 是 "1"、标题是 "a3"），所以按名字找样式时总是先换成 id。
/// </summary>
internal sealed class StyleSheet
{
    public sealed record StyleInfo(string Id, string Name, string Type, string? BasedOn, int? OutlineLevel, string? NumId, int? NumLevel, bool IsDefault, bool Custom);

    private readonly Dictionary<string, StyleInfo> _byId = new(StringComparer.Ordinal);
    private readonly Dictionary<string, StyleInfo> _byName = new(StringComparer.OrdinalIgnoreCase);

    public XDocument? Xml { get; }

    public StyleSheet(XDocument? styles)
    {
        Xml = styles;
        foreach (var style in styles?.Root?.Elements(Ns.W + "style") ?? [])
        {
            var id = style.Val("styleId");
            var name = style.Element(Ns.W + "name").Val();
            if (id == null)
            {
                continue;
            }

            var pPr = style.Element(Ns.W + "pPr");
            var outline = pPr?.Element(Ns.W + "outlineLvl").Val();
            var info = new StyleInfo(
                id,
                name ?? id,
                style.Val("type") ?? "paragraph",
                style.Element(Ns.W + "basedOn").Val(),
                outline != null && int.TryParse(outline, out var level) ? level : null,
                pPr?.Element(Ns.W + "numPr")?.Element(Ns.W + "numId").Val(),
                int.TryParse(pPr?.Element(Ns.W + "numPr")?.Element(Ns.W + "ilvl").Val(), out var ilvl) ? ilvl : null,
                style.Attribute(Ns.W + "default")?.Value is "1" or "true",
                style.Attribute(Ns.W + "customStyle")?.Value is "1" or "true");
            _byId[id] = info;
            _byName.TryAdd(info.Name, info);
        }
    }

    public StyleInfo? ById(string? id) => id != null && _byId.TryGetValue(id, out var style) ? style : null;

    public StyleInfo? ByName(string name) => _byName.TryGetValue(name.Trim(), out var style) ? style : null;

    public IEnumerable<StyleInfo> All => _byId.Values;

    /// <summary>某类样式的默认样式（段落 → Normal，表格 → Normal Table）。</summary>
    public StyleInfo? Default(string type) => _byId.Values.FirstOrDefault(s => s.Type == type && s.IsDefault);

    /// <summary>
    /// 沿 basedOn 链看样式有没有某个按字符的缩进（attribute 是 firstLineChars、leftChars 等）。
    /// 样式里是"首行缩进 2 字符"时，Word 导出 WordOpenXML 会在每个段落上另写一个折算好的 w:firstLine，并不是直接格式。
    /// </summary>
    public bool CharIndent(string? id, string attribute)
    {
        id ??= Default("paragraph")?.Id;
        for (var i = 0; i < 20 && ById(id) is { } style; i++, id = style.BasedOn)
        {
            var element = Xml?.Root?.Elements(Ns.W + "style").FirstOrDefault(e => e.Val("styleId") == style.Id);
            if (element?.Element(Ns.W + "pPr")?.Element(Ns.W + "ind").Val(attribute) is { } value)
            {
                return value != "0";
            }
        }

        return false;
    }

    /// <summary>沿 basedOn 链找大纲级别（0 = 一级标题）。</summary>
    public int? OutlineLevel(string? id)
    {
        for (var i = 0; i < 20 && ById(id) is { } style; i++, id = style.BasedOn)
        {
            if (style.OutlineLevel is { } level)
            {
                return level;
            }
        }

        return null;
    }

    /// <summary>沿 basedOn 链找样式自带的编号（标题多级编号就挂在标题样式上）。</summary>
    public (string NumId, int Level)? StyleNumbering(string? id)
    {
        for (var i = 0; i < 20 && ById(id) is { } style; i++, id = style.BasedOn)
        {
            if (style.NumId != null)
            {
                return (style.NumId, style.NumLevel ?? 0);
            }
        }

        return null;
    }

    /// <summary>给模型看、也能原样传回来的名字：内置样式的规范名首字母大写（heading 1 → Heading 1）。</summary>
    public string DisplayName(string? id) => ById(id) is { } style ? Display(style.Name) : id ?? "Normal";

    public static string Display(string name)
    {
        if (name.Length == 0 || !char.IsLower(name[0]))
        {
            return name;
        }

        var title = CultureInfo.InvariantCulture.TextInfo.ToTitleCase(name);
        return title.StartsWith("Toc ", StringComparison.Ordinal) || title.StartsWith("Toa ", StringComparison.Ordinal)
            ? title[..3].ToUpperInvariant() + title[3..]
            : title;
    }

    /// <summary>内置标题样式的级别（Heading 1 → 1），其它样式为 null。</summary>
    public int? HeadingLevel(string? id)
    {
        var name = ById(id)?.Name;
        return name != null && name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) &&
            int.TryParse(name.AsSpan(8), out var level) && level is >= 1 and <= 9
            ? level
            : null;
    }
}
