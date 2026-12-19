using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>一条边框线：Width 为 0 表示去掉这条边。</summary>
internal sealed record BorderLine(double Width, string? Color, string Style)
{
    public bool On => Width > 0;
}

/// <summary>
/// 边框写法（表格、单元格、段落共用）：逗号分隔的若干项，按顺序生效，每项只改它点名的边。
/// 一项是 "边[:宽度][:颜色][:线型]" 或 "边:none"，冒号后的部分顺序随意，如 top:1.5、insideH:0.5:#999999、bottom:double。
/// 边：top bottom left right insideH insideV header（表头下面那条线）；outside、inside、all 是几条边的合称；
/// 单独的 none 去掉全部边框；threeLine 是三线表（上下 1.5 磅，表头下 0.75 磅，其余去掉）。
/// </summary>
internal sealed class BorderSpec
{
    public const string Help =
        "Comma-separated items applied in order; each changes only the sides it names. Item: side[:width][:color][:style] or side:none " +
        "(width in points, style single|double|dashed|dotted). Sides: top bottom left right insideH insideV header (line under the header row), " +
        "diagonalDown (斜线表头: top-left to bottom-right) diagonalUp, " +
        "outside, inside, all. \"none\" removes every border; \"threeLine\" = 三线表 (1.5pt top and bottom, 0.75pt under the header row, nothing else). " +
        "Example, open-sided table with thick top/bottom: \"all:0.5,top:1.5,bottom:1.5,left:none,right:none\".";

    public static readonly string[] TableSides = ["top", "bottom", "left", "right", "insideH", "insideV", "header", "diagonalDown", "diagonalUp"];

    /// <summary>边名 → 最终设置；没有出现的边不改。</summary>
    public Dictionary<string, BorderLine> Sides { get; } = new(StringComparer.OrdinalIgnoreCase);

    public static BorderSpec Parse(string spec, string? defaultColor = null, double? defaultWidth = null)
    {
        var result = new BorderSpec();
        // "top: 1.5pt" 这类冒号两边带空格的写法先收紧，再按逗号、分号、空格分项
        var items = Regex.Replace(spec, @"\s*:\s*", ":").Split([',', ';', ' '], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (items.Length == 0)
        {
            throw new McpException("Empty borders value. " + Help);
        }

        foreach (var item in items)
        {
            var parts = item.Split(':', StringSplitOptions.TrimEntries);
            var name = parts[0].ToLowerInvariant();
            if (name is "threeline" or "three-line" or "三线表" or "三线")
            {
                foreach (var side in TableSides)
                {
                    result.Sides[side] = Off;
                }

                result.Sides["top"] = result.Sides["bottom"] = new BorderLine(1.5, defaultColor, "single");
                result.Sides["header"] = new BorderLine(0.75, defaultColor, "single");
                continue;
            }

            if (parts.Length == 1 && name is "none" or "nil" or "0" or "false")
            {
                foreach (var side in TableSides)
                {
                    result.Sides[side] = Off;
                }

                continue;
            }

            var line = Line(item, parts.Skip(1), defaultColor, defaultWidth);
            foreach (var side in Expand(name, item))
            {
                result.Sides[side] = line;
            }
        }

        return result;
    }

    private static readonly BorderLine Off = new(0, null, "single");

    private static IEnumerable<string> Expand(string name, string item) => name switch
    {
        "top" or "bottom" or "left" or "right" or "header" => [name],
        "diagonaldown" or "diagonal" or "tl2br" or "slash" => ["diagonalDown"],
        "diagonalup" or "tr2bl" or "backslash" => ["diagonalUp"],
        "insideh" or "horizontal" or "insidehorizontal" or "h" or "between" => ["insideH"],
        "insidev" or "vertical" or "insidevertical" or "v" => ["insideV"],
        "outside" or "box" or "outer" or "border" => ["top", "bottom", "left", "right"],
        "inside" or "inner" => ["insideH", "insideV"],
        "all" or "grid" => ["top", "bottom", "left", "right", "insideH", "insideV"],
        _ => throw new McpException($"Unknown border side in '{item}'. " + Help),
    };

    private static BorderLine Line(string item, IEnumerable<string> parts, string? defaultColor, double? defaultWidth)
    {
        double? width = null;
        var color = defaultColor;
        var style = "single";
        foreach (var raw in parts)
        {
            var part = raw.ToLowerInvariant();
            if (part is "none" or "nil" or "off" or "false")
            {
                return Off;
            }

            if (part is "single" or "solid" or "double" or "dashed" or "dash" or "dotted" or "dot")
            {
                style = part switch
                {
                    "solid" => "single",
                    "dash" => "dashed",
                    "dot" => "dotted",
                    _ => part,
                };
            }
            else if (double.TryParse(part.Replace("pt", "", StringComparison.Ordinal), NumberStyles.Float, CultureInfo.InvariantCulture, out var points))
            {
                width = points;
            }
            else if (WordMlWriter.Hex(raw) != null || Units.IsTheme(raw) || part is "auto")
            {
                color = raw;
            }
            else
            {
                throw new McpException($"Cannot read '{raw}' in border '{item}'. " + Help);
            }
        }

        return width is 0 ? Off : new BorderLine(width ?? defaultWidth ?? 0.5, color, style);
    }

    /// <summary>Word 只支持这几档线宽（磅），取最接近的一档。</summary>
    private static readonly (double Points, Word.WdLineWidth Width)[] Widths =
    [
        (0.25, Word.WdLineWidth.wdLineWidth025pt), (0.5, Word.WdLineWidth.wdLineWidth050pt), (0.75, Word.WdLineWidth.wdLineWidth075pt),
        (1, Word.WdLineWidth.wdLineWidth100pt), (1.5, Word.WdLineWidth.wdLineWidth150pt), (2.25, Word.WdLineWidth.wdLineWidth225pt),
        (3, Word.WdLineWidth.wdLineWidth300pt), (4.5, Word.WdLineWidth.wdLineWidth450pt), (6, Word.WdLineWidth.wdLineWidth600pt),
    ];

    public static (double Points, Word.WdLineWidth Width) Nearest(double points) => Widths.MinBy(w => Math.Abs(w.Points - points));

    /// <summary>用 COM 设一条边。</summary>
    public static void Apply(Word.Border border, BorderLine line)
    {
        if (!line.On)
        {
            border.LineStyle = Word.WdLineStyle.wdLineStyleNone;
            return;
        }

        border.LineStyle = line.Style switch
        {
            "double" => Word.WdLineStyle.wdLineStyleDouble,
            "dashed" => Word.WdLineStyle.wdLineStyleDashSmallGap,
            "dotted" => Word.WdLineStyle.wdLineStyleDot,
            _ => Word.WdLineStyle.wdLineStyleSingle,
        };
        border.LineWidth = Nearest(line.Width).Width;
        border.Color = line.Color != null ? (Word.WdColor)Units.Bgr(line.Color) : Word.WdColor.wdColorAutomatic;
    }

    /// <summary>WordprocessingML 的一条边（w:top、w:insideH 等）。</summary>
    public static XElement Xml(XName name, BorderLine line)
    {
        var w = Ns.W;
        if (!line.On)
        {
            return new XElement(name, new XAttribute(w + "val", "nil"));
        }

        var eighths = (int)Math.Round(Nearest(line.Width).Points * 8);
        return new XElement(name,
            new XAttribute(w + "val", line.Style),
            new XAttribute(w + "sz", eighths.ToString(CultureInfo.InvariantCulture)),
            new XAttribute(w + "space", "0"),
            new XAttribute(w + "color", line.Color != null ? WordMlWriter.Hex(line.Color) ?? "auto" : "auto"));
    }
}
