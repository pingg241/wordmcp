using System.Xml.Linq;

namespace WordMcp.Charts;

/// <summary>图表的配色规则（colors 部件）：第 n 个系列用第 n % 6 个颜色，再按 n / 6 叠加一档明暗变化。</summary>
internal sealed class Palette(List<XElement> colors, List<XElement> variations)
{
    private static readonly XNamespace Cs = "http://schemas.microsoft.com/office/drawing/2012/chartStyle";

    public static Palette Parse(byte[] colorsPart)
    {
        using var stream = new MemoryStream(colorsPart);
        var root = XDocument.Load(stream).Root!;
        var colors = root.Elements().Where(e => e.Name.Namespace == Opc.A).ToList();
        var variations = root.Elements(Cs + "variation").ToList();
        return new Palette(colors.Count > 0 ? colors : [new XElement(Opc.A + "schemeClr", new XAttribute("val", "accent1"))],
            variations.Count > 0 ? variations : [new XElement(Cs + "variation")]);
    }

    public XElement Color(int index)
    {
        var color = new XElement(colors[index % colors.Count]);
        color.Add(variations[index / colors.Count % variations.Count].Elements().Select(e => new XElement(e)));
        return color;
    }
}
