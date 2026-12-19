using System.Globalization;

namespace WordMcp;

/// <summary>"#RRGGBB" 和 Word 颜色值（BGR 整数）之间的换算。</summary>
internal static class Colors
{
    /// <summary>"#RRGGBB" / "#RGB" → Word 的 BGR 整数。</summary>
    public static int Parse(string value)
    {
        var hex = value.Trim().TrimStart('#');
        if (hex.Length == 3)
        {
            hex = string.Concat(hex.Select(c => new string(c, 2)));
        }

        if (hex.Length != 6 || !int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb))
        {
            throw new McpException($"Invalid color '{value}'. Use #RRGGBB, e.g. #1F4E79.");
        }

        var r = (rgb >> 16) & 0xFF;
        var g = (rgb >> 8) & 0xFF;
        var b = rgb & 0xFF;
        return r | (g << 8) | (b << 16);
    }

    public static string Format(int bgr) =>
        $"#{bgr & 0xFF:X2}{(bgr >> 8) & 0xFF:X2}{(bgr >> 16) & 0xFF:X2}";
}
