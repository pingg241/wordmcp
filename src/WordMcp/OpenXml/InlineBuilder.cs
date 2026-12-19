using System.Globalization;
using System.Text;

namespace WordMcp.OpenXml;

/// <summary>文字的直接格式（不含样式带来的格式）。读取时用来决定输出哪些标记。</summary>
internal readonly record struct Fmt(
    bool Bold, bool Italic, string? Underline, bool Strike, bool DoubleStrike, string? VertAlign, string? Color, string? Highlight,
    double? Size, string? Font, string? EastAsiaFont, string? Shading, bool Caps, bool SmallCaps, bool Hidden, string? CharStyle,
    bool Inserted, bool Deleted)
{
    public static readonly Fmt Plain = default;

    private static readonly HashSet<string> Monospace = new(StringComparer.OrdinalIgnoreCase)
    {
        "Consolas", "Courier New", "Courier", "Cascadia Code", "Cascadia Mono", "Lucida Console", "Menlo", "Monaco",
        "Source Code Pro", "JetBrains Mono", "Fira Code", "Fira Mono", "Inconsolata", "Roboto Mono",
    };

    /// <summary>只有等宽字体这一项直接格式：读成 `code`。</summary>
    public bool IsCode => Font != null && Monospace.Contains(Font) &&
        this with { Font = null, EastAsiaFont = null, Shading = null, Size = null } == Plain;
}

/// <summary>
/// 一段文字的内容片段，最后渲染成本服务使用的轻量 markdown（与写入时的写法相同）。
/// Raw 片段是已经写好的标记（[[image 1]]、$公式$ 等），不再转义。
/// </summary>
internal sealed class InlineBuilder
{
    private sealed record Segment(string Text, Fmt Fmt, string? Link, bool Raw, string Plain);

    private const string Escapable = "\\*`$[]~^";

    private readonly List<Segment> _segments = [];
    private string? _link;

    public int Count => _segments.Count;

    public void Text(string text, Fmt fmt)
    {
        if (text.Length > 0)
        {
            _segments.Add(new Segment(text, fmt, _link, false, text));
        }
    }

    public void Raw(string markdown, string plain) => _segments.Add(new Segment(markdown, Fmt.Plain, _link, true, plain));

    public void BeginLink(string? target) => _link = target;

    public void EndLink() => _link = null;

    /// <summary>把 start 之后的片段换成一个域标记：[[field 代码|结果]]。</summary>
    public void WrapField(int start, string code)
    {
        start = Math.Clamp(start, 0, _segments.Count);
        var result = _segments.Skip(start).ToList();
        _segments.RemoveRange(start, _segments.Count - start);
        var rendered = Render(result).Replace("]]", "] ]", StringComparison.Ordinal);
        var plain = string.Concat(result.Select(s => s.Plain));
        _segments.Add(new Segment(rendered.Length > 0 ? $"[[field {code}|{rendered}]]" : $"[[field {code}]]", Fmt.Plain, _link, true, plain));
    }

    /// <summary>超链接域：把结果片段标成指向 url 的链接。</summary>
    public void WrapLink(int start, string url)
    {
        for (var i = Math.Clamp(start, 0, _segments.Count); i < _segments.Count; i++)
        {
            _segments[i] = _segments[i] with { Link = url };
        }
    }

    public string PlainText() => string.Concat(_segments.Select(s => s.Plain));

    /// <summary>有文字，且所有文字都是等宽字体：代码块里的一行。</summary>
    public bool AllCode => _segments.Any(s => !s.Raw && s.Text.Trim().Length > 0) &&
        _segments.All(s => !s.Raw && (s.Fmt.IsCode || s.Text.Trim().Length == 0));

    public string Render() => Render(_segments);

    private static string Render(List<Segment> segments)
    {
        var text = new StringBuilder();
        var i = 0;
        while (i < segments.Count)
        {
            var link = segments[i].Link;
            var j = i;
            while (j < segments.Count && segments[j].Link == link)
            {
                j++;
            }

            var group = segments.GetRange(i, j - i);
            if (link != null)
            {
                // 链接文字套着"超链接"字符样式是常态，不必标出
                group = group.Select(s => s.Fmt.CharStyle is "Hyperlink" or "FollowedHyperlink" ? s with { Fmt = s.Fmt with { CharStyle = null } } : s).ToList();
            }

            var inner = RenderFormatted(group);
            text.Append(link != null ? $"[{inner}]({link.Replace(" ", "%20", StringComparison.Ordinal)})" : inner);
            i = j;
        }

        return text.ToString();
    }

    private static string RenderFormatted(List<Segment> segments)
    {
        var text = new StringBuilder();
        var i = 0;
        while (i < segments.Count)
        {
            if (segments[i].Raw)
            {
                text.Append(segments[i].Text);
                i++;
                continue;
            }

            var fmt = segments[i].Fmt;
            var run = new StringBuilder();
            while (i < segments.Count && !segments[i].Raw && segments[i].Fmt == fmt)
            {
                run.Append(segments[i].Text);
                i++;
            }

            text.Append(Format(run.ToString(), fmt));
        }

        return text.ToString();
    }

    private static string Format(string text, Fmt fmt)
    {
        if (fmt == Fmt.Plain || text.Trim().Length == 0)
        {
            return Escape(text);
        }

        // 强调标记不能贴着空白，首尾空白放到标记外面
        var core = text.Trim();
        var lead = text[..text.IndexOf(core, StringComparison.Ordinal)];
        var trail = text[(lead.Length + core.Length)..];

        string result;
        if (fmt.IsCode && !core.Contains('`'))
        {
            result = $"`{core}`";
        }
        else
        {
            result = Escape(core);
            if (fmt.VertAlign == "superscript")
            {
                result = $"<sup>{result}</sup>";
            }
            else if (fmt.VertAlign == "subscript")
            {
                result = $"<sub>{result}</sub>";
            }

            if (fmt.Strike)
            {
                result = $"~~{result}~~";
            }

            result = (fmt.Bold, fmt.Italic) switch
            {
                (true, true) => $"***{result}***",
                (true, false) => $"**{result}**",
                (false, true) => $"*{result}*",
                _ => result,
            };

            var attrs = new List<string>();
            if (fmt.Underline != null)
            {
                attrs.Add(fmt.Underline == "single" ? "u" : $"u={fmt.Underline}");
            }

            if (fmt.DoubleStrike)
            {
                attrs.Add("dstrike");
            }

            if (fmt.Color != null)
            {
                attrs.Add($"color={fmt.Color}");
            }

            if (fmt.Highlight != null)
            {
                attrs.Add($"highlight={fmt.Highlight}");
            }

            if (fmt.Shading != null)
            {
                attrs.Add($"bg={fmt.Shading}");
            }

            if (fmt.Size is { } size)
            {
                attrs.Add($"size={size.ToString(CultureInfo.InvariantCulture)}");
            }

            if (fmt.Font != null)
            {
                attrs.Add($"font=\"{fmt.Font}\"");
            }

            if (fmt.EastAsiaFont != null && fmt.EastAsiaFont != fmt.Font)
            {
                attrs.Add($"eafont=\"{fmt.EastAsiaFont}\"");
            }

            if (fmt.Caps)
            {
                attrs.Add("caps");
            }

            if (fmt.SmallCaps)
            {
                attrs.Add("smallcaps");
            }

            if (fmt.Hidden)
            {
                attrs.Add("hidden");
            }

            if (fmt.CharStyle != null)
            {
                attrs.Add($"style=\"{fmt.CharStyle}\"");
            }

            if (attrs.Count > 0)
            {
                result = $"[{result}]{{{string.Join(' ', attrs)}}}";
            }
        }

        if (fmt.Inserted)
        {
            result = $"{{++{result}++}}";
        }
        else if (fmt.Deleted)
        {
            result = $"{{--{result}--}}";
        }

        return lead + result + trail;
    }

    public static string Escape(string text)
    {
        if (text.IndexOfAny(Escapable.ToCharArray()) < 0)
        {
            return text;
        }

        var result = new StringBuilder(text.Length + 8);
        foreach (var c in text)
        {
            if (Escapable.Contains(c))
            {
                result.Append('\\');
            }

            result.Append(c);
        }

        return result.ToString();
    }
}
