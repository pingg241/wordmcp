using System.Globalization;

namespace WordMcp.Markdown;

/// <summary>解析后的块。</summary>
internal abstract record MdBlock(MdAttrs Attrs);

internal enum MdParaKind
{
    Normal,
    Heading,
    Bullet,
    Numbered,
    Quote,
    Caption,

    /// <summary>列表项下面缩进的续行：没有项目符号，缩进与该级列表对齐。</summary>
    ListContinue,
}

internal sealed record MdPara(MdParaKind Kind, int Level, List<MdInline> Content, MdAttrs Attrs, string? CaptionLabel = null) : MdBlock(Attrs);

internal sealed record MdCode(List<string> Lines, string? Language, MdAttrs Attrs) : MdBlock(Attrs);

internal sealed record MdTable(List<List<MdCell>> Rows, List<string?> Aligns, MdAttrs Attrs) : MdBlock(Attrs);

internal sealed record MdCell(List<List<MdInline>> Paragraphs, bool MergeLeft, bool MergeUp);

/// <summary>独立公式；Number 是公式编号（"(1)"），排在右边。</summary>
internal sealed record MdMath(string Latex, MdAttrs Attrs, string? Number = null) : MdBlock(Attrs);

/// <summary>[[pagebreak]]、[[columnbreak]]、[[section nextPage]]、[[toc 1-3]] 这类独占一行的指令。</summary>
internal sealed record MdDirective(string Name, string Args, MdAttrs Attrs) : MdBlock(Attrs);

internal sealed record MdRule(MdAttrs Attrs) : MdBlock(Attrs);

internal abstract record MdInline;

internal sealed record MdText(string Text, MdStyle Style) : MdInline;

/// <summary>行内内容的纯文本（脚注等只接受纯文本的场合）。</summary>
internal static class MdPlain
{
    public static string Text(IEnumerable<MdInline> inlines) => string.Concat(inlines.Select(i => i switch
    {
        MdText t => t.Text,
        MdLink l => Text(l.Content),
        MdInlineMath m => m.Latex,
        MdBookmark { Content: { } c } => Text(c),
        MdBreak { Kind: "line" } => "\v",
        _ => "",
    }));
}

internal sealed record MdLink(string Target, List<MdInline> Content) : MdInline;

internal sealed record MdInlineMath(string Latex) : MdInline;

internal sealed record MdImage(string Path, string Alt, MdAttrs Attrs) : MdInline;

internal sealed record MdFootnote(List<MdInline> Content, bool Endnote) : MdInline;

internal sealed record MdField(string Code, MdStyle Style) : MdInline;

/// <summary>图表（没有 markdown 写法，由 add_chart 生成）：图表部件（普通图表或新式图表）和它的样式、配色部件，大小按磅。</summary>
internal sealed record MdChart(System.Xml.Linq.XDocument Chart, bool Modern, byte[] Style, byte[] Colors, double Width, double Height, string Description) : MdInline;

/// <summary>line、page、column。</summary>
internal sealed record MdBreak(string Kind) : MdInline;

/// <summary>书签：Content 为 null 时是一个位置（[[#name]]），否则包住这段文字（[文字]{#name}）。</summary>
internal sealed record MdBookmark(string Name, List<MdInline>? Content) : MdInline;

/// <summary>文字格式。null 表示不设置（沿用样式）。</summary>
internal sealed record MdStyle
{
    public static readonly MdStyle Plain = new();

    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public string? Underline { get; init; }
    public bool? Strike { get; init; }
    public bool? DoubleStrike { get; init; }
    public bool Superscript { get; init; }
    public bool Subscript { get; init; }
    public bool Code { get; init; }
    public string? Color { get; init; }
    public string? Highlight { get; init; }
    public string? Shading { get; init; }
    public double? Size { get; init; }
    public string? Font { get; init; }
    public string? EastAsiaFont { get; init; }
    public bool? Caps { get; init; }
    public bool? SmallCaps { get; init; }
    public bool? Hidden { get; init; }
    public string? CharStyle { get; init; }
    public double? Spacing { get; init; }

    /// <summary>把 {…} 里的文字格式属性叠加上去。</summary>
    public MdStyle With(MdAttrs attrs)
    {
        var style = this;
        foreach (var (key, value) in attrs.Values)
        {
            style = key switch
            {
                "b" or "bold" => style with { Bold = Flag(value) },
                "i" or "italic" => style with { Italic = Flag(value) },
                "u" or "underline" => style with { Underline = value is null or "true" or "1" ? "single" : value is "false" or "0" or "none" ? "none" : value },
                "s" or "strike" => style with { Strike = Flag(value) },
                "dstrike" => style with { DoubleStrike = Flag(value) },
                "sup" => style with { Superscript = Flag(value) },
                "sub" => style with { Subscript = Flag(value) },
                "code" => style with { Code = Flag(value) },
                "color" => style with { Color = value },
                "highlight" => style with { Highlight = value },
                "bg" or "shading" => style with { Shading = value },
                "size" => style with { Size = MdAttrs.Points(value!) },
                "font" => style with { Font = value },
                "eafont" => style with { EastAsiaFont = value },
                "caps" => style with { Caps = Flag(value) },
                "smallcaps" => style with { SmallCaps = Flag(value) },
                "hidden" => style with { Hidden = Flag(value) },
                "spacing" => style with { Spacing = MdAttrs.Points(value!) },
                "style" when attrs.Inline => style with { CharStyle = value },
                _ => style,
            };
        }

        return style;
    }

    private static bool Flag(string? value) => value is null or "true" or "1" or "yes" or "on";
}

/// <summary>
/// {key=value key2="带空格的值" flag #书签} 形式的属性。值不带单位时按磅，可写 cm、mm、in、pt。
/// </summary>
internal sealed class MdAttrs
{
    public static readonly MdAttrs None = new([], null, false);

    // 认得的键：只有全部是这些键时才把行尾的 {…} 当作属性，免得误吞正文里的花括号
    private static readonly HashSet<string> Known = new(StringComparer.OrdinalIgnoreCase)
    {
        "style", "align", "indent", "left", "right", "firstline", "first", "hanging", "before", "after", "line", "spacing",
        "keep", "keepnext", "keeplines", "pagebreak", "outline", "b", "bold", "i", "italic", "u", "underline", "s", "strike",
        "dstrike", "sup", "sub", "code", "color", "highlight", "bg", "shading", "size", "font", "eafont", "caps", "smallcaps",
        "hidden", "width", "height", "header", "widths", "caption", "start", "restart", "border", "borders", "valign", "wrap",
        "autofit", "format", "number", "level", "fill", "cellpadding", "rowheight", "repeat", "headercolor", "headerfill", "banded",
        "position", "shadow", "outlinelevel", "nonumber", "tabs",
    };

    public MdAttrs(List<KeyValuePair<string, string?>> values, string? id, bool inline)
    {
        Values = values;
        Id = id;
        Inline = inline;
    }

    public List<KeyValuePair<string, string?>> Values { get; }

    /// <summary>#书签名。</summary>
    public string? Id { get; }

    /// <summary>行内的 [文字]{…}：style 指字符样式；行尾属性里 style 指段落样式。</summary>
    public bool Inline { get; }

    public bool IsEmpty => Values.Count == 0 && Id == null;

    public string? this[string key] => Values.LastOrDefault(v => v.Key.Equals(key, StringComparison.OrdinalIgnoreCase)).Value;

    public bool Has(string key) => Values.Any(v => v.Key.Equals(key, StringComparison.OrdinalIgnoreCase));

    public double? Number(string key) => this[key] is { } value ? Points(value) : null;

    /// <summary>"12"、"12pt"、"2cm"、"10mm"、"1in" → 磅。</summary>
    public static double Points(string value)
    {
        var text = value.Trim().ToLowerInvariant();
        double factor = 1;
        foreach (var (suffix, f) in new[] { ("pt", 1.0), ("cm", 72 / 2.54), ("mm", 72 / 25.4), ("in", 72.0), ("px", 0.75) })
        {
            if (text.EndsWith(suffix, StringComparison.Ordinal))
            {
                text = text[..^suffix.Length];
                factor = f;
                break;
            }
        }

        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
            ? number * factor
            : throw new McpException($"Invalid length '{value}'. Use a number of points or a value with pt, cm, mm or in.");
    }

    /// <summary>解析 {…} 的内部；不是属性写法（有不认识的键）时返回 null。</summary>
    public static MdAttrs? Parse(string inner, bool inline)
    {
        var values = new List<KeyValuePair<string, string?>>();
        string? id = null;
        var i = 0;
        while (i < inner.Length)
        {
            while (i < inner.Length && char.IsWhiteSpace(inner[i]))
            {
                i++;
            }

            if (i >= inner.Length)
            {
                break;
            }

            if (inner[i] == '#')
            {
                var start = ++i;
                while (i < inner.Length && !char.IsWhiteSpace(inner[i]))
                {
                    i++;
                }

                id = inner[start..i];
                if (id.Length == 0)
                {
                    return null;
                }

                continue;
            }

            var keyStart = i;
            while (i < inner.Length && (char.IsLetterOrDigit(inner[i]) || inner[i] == '-'))
            {
                i++;
            }

            var key = inner[keyStart..i];
            if (key.Length == 0 || !Known.Contains(key))
            {
                return null;
            }

            string? value = null;
            if (i < inner.Length && inner[i] == '=')
            {
                i++;
                if (i < inner.Length && inner[i] is '"' or '\'')
                {
                    var quote = inner[i++];
                    var end = inner.IndexOf(quote, i);
                    if (end < 0)
                    {
                        return null;
                    }

                    value = inner[i..end];
                    i = end + 1;
                }
                else
                {
                    var start = i;
                    while (i < inner.Length && !char.IsWhiteSpace(inner[i]))
                    {
                        i++;
                    }

                    value = inner[start..i];
                }
            }
            else if (i < inner.Length && !char.IsWhiteSpace(inner[i]))
            {
                return null;
            }

            values.Add(new(key.ToLowerInvariant(), value));
        }

        return values.Count == 0 && id == null ? null : new MdAttrs(values, id, inline);
    }
}
