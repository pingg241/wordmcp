using System.Globalization;
using System.Text.Json;
using WordMcp.Markdown;
using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>工具参数里的长度和颜色。长度可以是数字（磅）或带单位的字符串（"2cm"、"10mm"、"0.5in"、"12pt"，缩进还可以是 "2ch" 字符）。</summary>
internal static class Units
{
    public const string LengthHelp = "points, or a string with unit: \"2cm\", \"10mm\", \"0.5in\"";

    public static double? Points(JsonElement? value) => value?.ValueKind switch
    {
        null or JsonValueKind.Null or JsonValueKind.Undefined => null,
        JsonValueKind.Number => value.Value.GetDouble(),
        JsonValueKind.String => MdAttrs.Points(value.Value.GetString()!),
        _ => throw new McpException($"Invalid length {value.Value.GetRawText()}; use a number of points or a string like \"2cm\"."),
    };

    /// <summary>缩进：返回 (数值, 是否按字符)。</summary>
    public static (double Value, bool Chars)? Indent(JsonElement? value)
    {
        if (value?.ValueKind == JsonValueKind.String && value.Value.GetString()!.Trim().ToLowerInvariant() is var text && text.EndsWith("ch", StringComparison.Ordinal) &&
            double.TryParse(text[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var chars))
        {
            return (chars, true);
        }

        return Points(value) is { } points ? (points, false) : null;
    }

    private static readonly Dictionary<string, Word.WdThemeColorIndex> ThemeColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["accent1"] = Word.WdThemeColorIndex.wdThemeColorAccent1, ["accent2"] = Word.WdThemeColorIndex.wdThemeColorAccent2,
        ["accent3"] = Word.WdThemeColorIndex.wdThemeColorAccent3, ["accent4"] = Word.WdThemeColorIndex.wdThemeColorAccent4,
        ["accent5"] = Word.WdThemeColorIndex.wdThemeColorAccent5, ["accent6"] = Word.WdThemeColorIndex.wdThemeColorAccent6,
        ["text1"] = Word.WdThemeColorIndex.wdThemeColorText1, ["text2"] = Word.WdThemeColorIndex.wdThemeColorText2,
        ["dark1"] = Word.WdThemeColorIndex.wdThemeColorText1, ["dark2"] = Word.WdThemeColorIndex.wdThemeColorText2,
        ["background1"] = Word.WdThemeColorIndex.wdThemeColorBackground1, ["background2"] = Word.WdThemeColorIndex.wdThemeColorBackground2,
        ["light1"] = Word.WdThemeColorIndex.wdThemeColorBackground1, ["light2"] = Word.WdThemeColorIndex.wdThemeColorBackground2,
        ["hyperlink"] = Word.WdThemeColorIndex.wdThemeColorHyperlink,
    };

    public static bool IsTheme(string color) => ThemeColors.ContainsKey(color.Trim());

    public static Word.WdThemeColorIndex? ThemeColor(string color) => ThemeColors.TryGetValue(color.Trim(), out var theme) ? theme : null;

    /// <summary>颜色 → Word 的 BGR 整数（主题色取 Office 默认主题的近似值）。"auto"/"none" 为 wdColorAutomatic。</summary>
    public static int Bgr(string color)
    {
        if (color.Trim() is "auto" or "none" or "automatic")
        {
            return (int)Word.WdColor.wdColorAutomatic;
        }

        var hex = WordMlWriter.Hex(color) ?? throw new McpException($"Invalid color '{color}'. Use #RRGGBB, a color name or accent1…accent6.");
        return Colors.Parse("#" + hex);
    }

    /// <summary>设置文字颜色：主题色写成对主题的引用，换主题后跟着变。</summary>
    public static void SetFontColor(Word.Font font, string color)
    {
        if (ThemeColors.TryGetValue(color.Trim(), out var theme))
        {
            font.TextColor.ObjectThemeColor = theme;
        }
        else
        {
            font.Color = (Word.WdColor)Bgr(color);
        }
    }

    private static readonly Dictionary<string, Word.WdColorIndex> HighlightColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["yellow"] = Word.WdColorIndex.wdYellow, ["green"] = Word.WdColorIndex.wdBrightGreen, ["brightgreen"] = Word.WdColorIndex.wdBrightGreen,
        ["cyan"] = Word.WdColorIndex.wdTurquoise, ["turquoise"] = Word.WdColorIndex.wdTurquoise, ["magenta"] = Word.WdColorIndex.wdPink,
        ["pink"] = Word.WdColorIndex.wdPink, ["blue"] = Word.WdColorIndex.wdBlue, ["red"] = Word.WdColorIndex.wdRed,
        ["darkblue"] = Word.WdColorIndex.wdDarkBlue, ["teal"] = Word.WdColorIndex.wdTeal, ["darkgreen"] = Word.WdColorIndex.wdGreen,
        ["violet"] = Word.WdColorIndex.wdViolet, ["darkred"] = Word.WdColorIndex.wdDarkRed, ["darkyellow"] = Word.WdColorIndex.wdDarkYellow,
        ["gray"] = Word.WdColorIndex.wdGray25, ["lightgray"] = Word.WdColorIndex.wdGray25, ["darkgray"] = Word.WdColorIndex.wdGray50,
        ["black"] = Word.WdColorIndex.wdBlack, ["white"] = Word.WdColorIndex.wdWhite, ["none"] = Word.WdColorIndex.wdNoHighlight,
    };

    public static Word.WdColorIndex Highlight(string color) =>
        HighlightColors.TryGetValue(color.Trim(), out var index)
            ? index
            : throw new McpException($"Highlight colors are: {string.Join(", ", HighlightColors.Keys)}. For any other color use `shading`.");

    public static Word.WdParagraphAlignment Alignment(string align) => align.Trim().ToLowerInvariant() switch
    {
        "left" or "start" => Word.WdParagraphAlignment.wdAlignParagraphLeft,
        "center" or "centre" or "middle" => Word.WdParagraphAlignment.wdAlignParagraphCenter,
        "right" or "end" => Word.WdParagraphAlignment.wdAlignParagraphRight,
        "justify" or "both" => Word.WdParagraphAlignment.wdAlignParagraphJustify,
        "distribute" => Word.WdParagraphAlignment.wdAlignParagraphDistribute,
        _ => throw new McpException($"Invalid alignment '{align}'. Use left, center, right, justify or distribute."),
    };

    public static Word.WdUnderline Underline(string value) => value.Trim().ToLowerInvariant() switch
    {
        "none" or "false" => Word.WdUnderline.wdUnderlineNone,
        "single" or "true" or "" => Word.WdUnderline.wdUnderlineSingle,
        "double" => Word.WdUnderline.wdUnderlineDouble,
        "thick" => Word.WdUnderline.wdUnderlineThick,
        "dotted" => Word.WdUnderline.wdUnderlineDotted,
        "dash" or "dashed" => Word.WdUnderline.wdUnderlineDash,
        "wave" or "wavy" => Word.WdUnderline.wdUnderlineWavy,
        "words" => Word.WdUnderline.wdUnderlineWords,
        _ => throw new McpException($"Invalid underline '{value}'. Use single, double, thick, dotted, dash, wave, words or none."),
    };
}
