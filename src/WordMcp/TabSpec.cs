using System.Globalization;
using System.Xml.Linq;
using WordMcp.Markdown;
using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>一个制表位：Position 是离左边距的磅数。</summary>
internal sealed record TabStop(string Align, double Position, string Leader);

/// <summary>
/// 制表位写法（format_paragraph 的 tabStops、markdown 段尾的 tabs=）：逗号分隔，每项 "对齐:位置[:前导符]"，
/// 如 center:8cm, right:end:dots。位置可写长度、middle（版心正中）、end（右边距处）；clear 先清掉原有的制表位。
/// </summary>
internal static class TabSpec
{
    public const string Help =
        "Tab stops, comma separated: align:position[:leader], align left|center|right|decimal|bar, position a length (\"8cm\", 120) or " +
        "middle (center of the text area) / end (right margin), leader none|dots|dashes|line. \"clear\" first removes existing stops. " +
        "Example: \"center:middle,right:end\" puts tab-separated text in the middle and at the right margin; \"right:end:dots\" is a dotted leader line.";

    public static (bool Clear, List<TabStop> Stops) Parse(string spec, double textWidth)
    {
        var clear = false;
        var stops = new List<TabStop>();
        foreach (var item in spec.Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var parts = item.Split(':', StringSplitOptions.TrimEntries);
            if (parts is ["clear" or "none"])
            {
                clear = true;
                continue;
            }

            if (parts.Length < 2)
            {
                throw new McpException($"Tab stop '{item}' needs a position. " + Help);
            }

            var align = parts[0].ToLowerInvariant() switch
            {
                "left" or "start" => "left",
                "center" or "centre" or "middle" => "center",
                "right" or "end" => "right",
                "decimal" => "decimal",
                "bar" => "bar",
                _ => throw new McpException($"Unknown tab alignment in '{item}'. " + Help),
            };
            var position = parts[1].ToLowerInvariant() switch
            {
                "middle" or "center" or "centre" => textWidth / 2,
                "end" or "right" or "margin" => textWidth,
                var length => Length(length, item),
            };
            var leader = parts.Length > 2
                ? parts[2].ToLowerInvariant() switch
                {
                    "none" => "none",
                    "dot" or "dots" or "dotted" => "dot",
                    "dash" or "dashes" or "hyphen" => "hyphen",
                    "line" or "underscore" or "underline" => "underscore",
                    "middledot" => "middleDot",
                    _ => throw new McpException($"Unknown tab leader in '{item}'. " + Help),
                }
                : "none";
            stops.Add(new TabStop(align, position, leader));
        }

        return (clear, stops);
    }

    private static double Length(string text, string item)
    {
        try
        {
            return MdAttrs.Points(text);
        }
        catch (Exception e) when (e is FormatException or McpException)
        {
            throw new McpException($"Cannot read the position in tab stop '{item}'. " + Help);
        }
    }

    /// <summary>用 COM 设到段落格式上。</summary>
    public static void Apply(Word.ParagraphFormat format, string spec, double textWidth)
    {
        var (clear, stops) = Parse(spec, textWidth);
        if (clear)
        {
            format.TabStops.ClearAll();
        }

        foreach (var stop in stops)
        {
            format.TabStops.Add((float)stop.Position, stop.Align switch
            {
                "center" => Word.WdTabAlignment.wdAlignTabCenter,
                "right" => Word.WdTabAlignment.wdAlignTabRight,
                "decimal" => Word.WdTabAlignment.wdAlignTabDecimal,
                "bar" => Word.WdTabAlignment.wdAlignTabBar,
                _ => Word.WdTabAlignment.wdAlignTabLeft,
            }, stop.Leader switch
            {
                "dot" => Word.WdTabLeader.wdTabLeaderDots,
                "hyphen" => Word.WdTabLeader.wdTabLeaderDashes,
                "underscore" => Word.WdTabLeader.wdTabLeaderLines,
                "middleDot" => Word.WdTabLeader.wdTabLeaderMiddleDot,
                _ => Word.WdTabLeader.wdTabLeaderSpaces,
            });
        }
    }

    /// <summary>WordprocessingML 的 w:tabs。</summary>
    public static XElement? Xml(string spec, double textWidth)
    {
        var (_, stops) = Parse(spec, textWidth);
        if (stops.Count == 0)
        {
            return null;
        }

        var w = Ns.W;
        return new XElement(w + "tabs", stops.Select(stop => new XElement(w + "tab",
            new XAttribute(w + "val", stop.Align),
            new XAttribute(w + "leader", stop.Leader),
            new XAttribute(w + "pos", ((int)Math.Round(stop.Position * 20)).ToString(CultureInfo.InvariantCulture)))));
    }
}
