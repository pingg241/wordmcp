using System.Text;

namespace WordMcp.Markdown;

/// <summary>
/// 行内写法：**粗体** *斜体* ***粗斜体*** ~~删除线~~ `代码` $公式$ [链接](url) [文字]{color=#C00000 size=14 …}
/// ![图](路径){width=200} ^[脚注] &lt;sup&gt; &lt;sub&gt; &lt;u&gt; &lt;br&gt; 以及 [[field 代码]] [[page]] [[ref 书签]] [[#书签]] 等指令。
/// 反斜杠转义标点。格式标记不成对时按字面文字处理。
/// </summary>
internal sealed class InlineParser(string text)
{
    private static readonly Dictionary<string, Func<MdStyle, MdStyle>> Tags = new(StringComparer.OrdinalIgnoreCase)
    {
        ["u"] = s => s with { Underline = "single" },
        ["ins"] = s => s with { Underline = "single" },
        ["sup"] = s => s with { Superscript = true },
        ["sub"] = s => s with { Subscript = true },
        ["b"] = s => s with { Bold = true },
        ["strong"] = s => s with { Bold = true },
        ["i"] = s => s with { Italic = true },
        ["em"] = s => s with { Italic = true },
        ["s"] = s => s with { Strike = true },
        ["del"] = s => s with { Strike = true },
        ["strike"] = s => s with { Strike = true },
        ["mark"] = s => s with { Highlight = "yellow" },
        ["code"] = s => s with { Code = true },
        ["kbd"] = s => s with { Code = true },
        ["small"] = s => s with { SmallCaps = true },
    };

    public List<MdInline> Parse(MdStyle style) => Parse(text, style);

    private static List<MdInline> Parse(string s, MdStyle style)
    {
        var result = new List<MdInline>();
        var buffer = new StringBuilder();

        void Flush()
        {
            if (buffer.Length > 0)
            {
                result.Add(new MdText(buffer.ToString(), style));
                buffer.Clear();
            }
        }

        void Add(MdInline inline)
        {
            Flush();
            result.Add(inline);
        }

        void AddRange(IEnumerable<MdInline> inlines)
        {
            Flush();
            result.AddRange(inlines);
        }

        var i = 0;
        while (i < s.Length)
        {
            var c = s[i];
            var next = i + 1 < s.Length ? s[i + 1] : '\0';

            if (c == '\\' && next != '\0' && (char.IsPunctuation(next) || char.IsSymbol(next)))
            {
                buffer.Append(next);
                i += 2;
                continue;
            }

            if (c == '`' && CodeSpan(s, i) is { } code)
            {
                Add(new MdText(code.Content, style with { Code = true }));
                i = code.End;
                continue;
            }

            if (c == '$' && next != '$' && InlineMath(s, i) is { } math)
            {
                Add(new MdInlineMath(math.Content));
                i = math.End;
                continue;
            }

            if (c == '!' && next == '[' && Image(s, i) is { } image)
            {
                Add(image.Image);
                i = image.End;
                continue;
            }

            if (c == '^' && next == '[' && Matching(s, i + 1, '[', ']') is var footEnd and > 0)
            {
                Add(new MdFootnote(Parse(s[(i + 2)..footEnd], MdStyle.Plain), Endnote: false));
                i = footEnd + 1;
                continue;
            }

            if (c == '[' && next == '[' && s.IndexOf("]]", i + 2, StringComparison.Ordinal) is var close and > 0)
            {
                var directive = Directive(s[(i + 2)..close].Trim(), style);
                if (directive != null)
                {
                    AddRange(directive);
                    i = close + 2;
                    continue;
                }
            }

            if (c == '[' && Matching(s, i, '[', ']') is var labelEnd and > 0)
            {
                var label = s[(i + 1)..labelEnd];
                var after = labelEnd + 1 < s.Length ? s[labelEnd + 1] : '\0';
                if (after == '(' && Matching(s, labelEnd + 1, '(', ')') is var urlEnd and > 0)
                {
                    Add(new MdLink(LinkTarget(s[(labelEnd + 2)..urlEnd]), Parse(label, style)));
                    i = urlEnd + 1;
                    continue;
                }

                if (after == '{' && s.IndexOf('}', labelEnd + 1) is var attrEnd and > 0 &&
                    MdAttrs.Parse(s[(labelEnd + 2)..attrEnd], inline: true) is { } attrs)
                {
                    var content = Parse(label, style.With(attrs));
                    if (attrs.Id != null)
                    {
                        Add(new MdBookmark(attrs.Id, content));
                    }
                    else
                    {
                        AddRange(content);
                    }

                    i = attrEnd + 1;
                    continue;
                }
            }

            if (c == '<' && Html(s, i, style) is { } html)
            {
                AddRange(html.Content);
                i = html.End;
                continue;
            }

            if (c is '*' or '_' && Emphasis(s, i) is { } emphasis)
            {
                var inner = emphasis.Run switch
                {
                    1 => style with { Italic = true },
                    2 => style with { Bold = true },
                    _ => style with { Bold = true, Italic = true },
                };
                AddRange(Parse(emphasis.Content, inner));
                i = emphasis.End;
                continue;
            }

            if (c == '~' && next == '~' && s.IndexOf("~~", i + 2, StringComparison.Ordinal) is var strikeEnd and > 0 && strikeEnd > i + 2)
            {
                AddRange(Parse(s[(i + 2)..strikeEnd], style with { Strike = true }));
                i = strikeEnd + 2;
                continue;
            }

            if (c == '{' && (next == '+' || next == '-') && i + 2 < s.Length && s[i + 2] == next)
            {
                // 读出的修订标记 {++插入++} {--删除--}：写回时插入的文字保留、删除的丢掉
                var end = s.IndexOf($"{next}{next}}}", i + 3, StringComparison.Ordinal);
                if (end > 0)
                {
                    if (next == '+')
                    {
                        AddRange(Parse(s[(i + 3)..end], style));
                    }

                    i = end + 3;
                    continue;
                }
            }

            buffer.Append(c);
            i++;
        }

        Flush();
        return result;
    }

    private static List<MdInline>? Directive(string body, MdStyle style)
    {
        var space = body.IndexOfAny([' ', ':']);
        var name = (space < 0 ? body : body[..space]).ToLowerInvariant();
        var args = space < 0 ? "" : body[(space + 1)..].Trim();
        if (name.StartsWith('#') && name.Length > 1)
        {
            return [new MdBookmark(body[1..].Trim(), null)];
        }

        MdInline? single = name switch
        {
            "field" => new MdField(args.Split('|')[0].Trim(), style),
            "page" => new MdField("PAGE", style),
            "pages" or "numpages" => new MdField("NUMPAGES", style),
            "sectionpages" => new MdField("SECTIONPAGES", style),
            "date" => new MdField(args.Length > 0 ? $"DATE \\@ \"{args}\"" : "DATE \\@ \"yyyy-MM-dd\"", style),
            "time" => new MdField(args.Length > 0 ? $"TIME \\@ \"{args}\"" : "TIME \\@ \"HH:mm\"", style),
            "ref" => new MdField($"REF {args} \\h", style),
            "pageref" => new MdField($"PAGEREF {args} \\h", style),
            "noteref" => new MdField($"NOTEREF {args} \\h", style),
            "seq" => new MdField($"SEQ {args} \\* ARABIC", style),
            "br" => new MdBreak("line"),
            "pagebreak" => new MdBreak("page"),
            "columnbreak" => new MdBreak("column"),
            "tab" => new MdText("\t", style),
            "endnote" => new MdFootnote(Parse(args, MdStyle.Plain), Endnote: true),
            "footnote" => new MdFootnote(Parse(args, MdStyle.Plain), Endnote: false),
            _ => null,
        };

        if (single != null)
        {
            return [single];
        }

        // 读出时的占位标记（图片、图表、批注……）不能凭文字重建，写回时略去
        return name is "image" or "chart" or "smartart" or "shape" or "textbox" or "group" or "object" or "comment" or "canvas" or "equation"
            ? []
            : null;
    }

    private static string LinkTarget(string raw)
    {
        var target = raw.Trim();

        // [文字](url "标题") 的标题部分不用
        var quote = target.IndexOf(" \"", StringComparison.Ordinal);
        if (quote > 0)
        {
            target = target[..quote];
        }

        return target.Trim('<', '>').Replace("%20", " ", StringComparison.Ordinal);
    }

    private static (string Content, int End)? CodeSpan(string s, int start)
    {
        var run = 0;
        while (start + run < s.Length && s[start + run] == '`')
        {
            run++;
        }

        var fence = new string('`', run);
        var end = s.IndexOf(fence, start + run, StringComparison.Ordinal);
        if (end < 0)
        {
            return null;
        }

        var content = s[(start + run)..end];

        // `` `x` `` 这种两侧各留一个空格的写法
        if (run > 1 && content.Length >= 2 && content[0] == ' ' && content[^1] == ' ')
        {
            content = content[1..^1];
        }

        return (content, end + run);
    }

    /// <summary>$…$：开头的 $ 后面不是空白，结尾的 $ 前面不是空白、后面不是数字（避免把 "$5 和 $10" 当公式）。</summary>
    private static (string Content, int End)? InlineMath(string s, int start)
    {
        if (start + 1 >= s.Length || char.IsWhiteSpace(s[start + 1]))
        {
            return null;
        }

        for (var j = start + 1; j < s.Length; j++)
        {
            if (s[j] == '\\')
            {
                j++;
                continue;
            }

            if (s[j] == '$')
            {
                if (char.IsWhiteSpace(s[j - 1]) || (j + 1 < s.Length && char.IsDigit(s[j + 1])))
                {
                    return null;
                }

                return (s[(start + 1)..j], j + 1);
            }
        }

        return null;
    }

    private static (MdImage Image, int End)? Image(string s, int start)
    {
        var altEnd = Matching(s, start + 1, '[', ']');
        if (altEnd < 0 || altEnd + 1 >= s.Length || s[altEnd + 1] != '(')
        {
            return null;
        }

        var pathEnd = Matching(s, altEnd + 1, '(', ')');
        if (pathEnd < 0)
        {
            return null;
        }

        var attrs = MdAttrs.None;
        var end = pathEnd + 1;
        if (end < s.Length && s[end] == '{' && s.IndexOf('}', end) is var attrEnd and > 0 &&
            MdAttrs.Parse(s[(end + 1)..attrEnd], inline: true) is { } parsed)
        {
            attrs = parsed;
            end = attrEnd + 1;
        }

        return (new MdImage(LinkTarget(s[(altEnd + 2)..pathEnd]), s[(start + 2)..altEnd], attrs), end);
    }

    private static (List<MdInline> Content, int End)? Html(string s, int start, MdStyle style)
    {
        var close = s.IndexOf('>', start);
        if (close < 0)
        {
            return null;
        }

        var tag = s[(start + 1)..close].Trim();
        if (tag.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || tag.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
            tag.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
        {
            return ([new MdLink(tag, [new MdText(tag, style)])], close + 1);
        }

        var name = tag.TrimEnd('/').Trim().ToLowerInvariant();
        if (name == "br")
        {
            return ([new MdBreak("line")], close + 1);
        }

        if (!Tags.TryGetValue(name, out var apply))
        {
            return null;
        }

        var endTag = $"</{name}>";
        var end = s.IndexOf(endTag, close + 1, StringComparison.OrdinalIgnoreCase);
        return end < 0 ? null : (Parse(s[(close + 1)..end], apply(style)), end + endTag.Length);
    }

    private static (int Run, string Content, int End)? Emphasis(string s, int start)
    {
        var marker = s[start];
        var run = 0;
        while (start + run < s.Length && s[start + run] == marker)
        {
            run++;
        }

        // 只从一串标记的开头算起（调用方失败后逐字前进，不能从串中间再试）；三个以上的下划线是填空的横线，不是强调
        if (run > 3 || start + run >= s.Length || char.IsWhiteSpace(s[start + run]) ||
            (start > 0 && s[start - 1] == marker) || (marker == '_' && run >= 3))
        {
            return null;
        }

        // _ 只在词边界上起作用，免得把 snake_case 当成斜体
        if (marker == '_' && start > 0 && char.IsLetterOrDigit(s[start - 1]))
        {
            return null;
        }

        for (var j = start + run; j < s.Length; j++)
        {
            if (s[j] == '\\')
            {
                j++;
                continue;
            }

            if (s[j] == '`' && CodeSpan(s, j) is { } code)
            {
                j = code.End - 1;
                continue;
            }

            if (s[j] != marker)
            {
                continue;
            }

            var closing = 0;
            while (j + closing < s.Length && s[j + closing] == marker)
            {
                closing++;
            }

            if (closing >= run && !char.IsWhiteSpace(s[j - 1]) &&
                !(marker == '_' && j + run < s.Length && char.IsLetterOrDigit(s[j + run])))
            {
                // ***a** b* 之类不完全对称的写法：从这串标记的末尾取 run 个作结束
                var end = j + closing - run;
                return (run, s[(start + run)..end], end + run);
            }

            j += closing - 1;
        }

        return null;
    }

    /// <summary>从 open 位置的开括号找配对的闭括号，跳过转义和代码；找不到返回 -1。</summary>
    private static int Matching(string s, int open, char left, char right)
    {
        var depth = 0;
        for (var j = open; j < s.Length; j++)
        {
            var c = s[j];
            if (c == '\\')
            {
                j++;
                continue;
            }

            if (c == '`' && CodeSpan(s, j) is { } code)
            {
                j = code.End - 1;
                continue;
            }

            if (c == left)
            {
                depth++;
            }
            else if (c == right && --depth == 0)
            {
                return j;
            }
        }

        return -1;
    }
}
