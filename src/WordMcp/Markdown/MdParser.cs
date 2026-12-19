using System.Text;
using System.Text.RegularExpressions;

namespace WordMcp.Markdown;

/// <summary>
/// 本服务的 markdown 写法 → 块列表。和标准 markdown 的主要区别：每行是一个段落（不需要空行分隔，空行忽略）。
/// 块：# 标题（1–9 级）、- / 1. 列表（按缩进分级）、> 引用、``` 代码块、| 表格 |、$$ 公式 $$、--- 分隔线、
/// [[pagebreak]] [[columnbreak]] [[section nextPage]] [[toc 1-3]] 指令、[[caption 图]] 题注、单独一行的 \ 或 {…} 是空段落。
/// 行尾 {style="…" align=center …} 设置段落属性。
/// </summary>
internal static partial class MdParser
{
    public static List<MdBlock> Parse(string markdown)
    {
        var lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        var blocks = new List<MdBlock>();
        var listIndents = new List<int>();
        var blankLines = 0;

        for (var i = 0; i < lines.Length; i++)
        {
            // 行首的制表符算缩进（四个空格）；行内的制表符是正文的一部分（页眉里左中右分栏等）
            var leading = lines[i].Length - lines[i].TrimStart(' ', '\t').Length;
            var raw = lines[i][..leading].Replace("\t", "    ") + lines[i][leading..];
            var line = raw.Trim();
            if (line.Length == 0)
            {
                blankLines++;
                continue;
            }

            // 单个空行照 markdown 习惯只是分隔；连续多个空行时，多出来的每个空行是一个空段落（模型想用空行留间距）
            for (var extra = 1; extra < blankLines && blocks.Count > 0; extra++)
            {
                blocks.Add(new MdPara(MdParaKind.Normal, 0, [], MdAttrs.None));
                listIndents.Clear();
            }

            blankLines = 0;

            // 代码块
            if (line.StartsWith("```", StringComparison.Ordinal) || line.StartsWith("~~~", StringComparison.Ordinal))
            {
                var fence = line[..3];
                var language = line[3..].Trim();
                var code = new List<string>();
                var indent = raw.Length - raw.TrimStart().Length;
                for (i++; i < lines.Length && !lines[i].Trim().StartsWith(fence, StringComparison.Ordinal); i++)
                {
                    code.Add(TrimIndent(lines[i], indent));
                }

                blocks.Add(new MdCode(code, language.Length > 0 ? language : null, MdAttrs.None));
                listIndents.Clear();
                continue;
            }

            // 公式块：$$ 单独一行开始，或 $$ … $$ 写在一行
            if (line.StartsWith("$$", StringComparison.Ordinal))
            {
                var (math, consumed) = ReadMath(lines, i);
                if (math != null)
                {
                    blocks.Add(math);
                    i = consumed;
                    listIndents.Clear();
                    continue;
                }
            }

            // 表格：| 开头且下一行是分隔行
            if (line.StartsWith('|') && i + 1 < lines.Length && IsTableSeparator(lines[i + 1]))
            {
                i = ReadTable(lines, i, blocks);
                listIndents.Clear();
                continue;
            }

            // 只有 {…} 的一行：带这些属性的空段落（{line=60pt} 当固定高度的间隔）
            if (line.StartsWith('{') && line.EndsWith('}') && MdAttrs.Parse(line[1..^1], inline: false) is { } only)
            {
                blocks.Add(new MdPara(MdParaKind.Normal, 0, [], only));
                listIndents.Clear();
                continue;
            }

            var (content, lineAttrs) = SplitAttrs(line);

            if (Directive().Match(content) is { Success: true } directive)
            {
                blocks.Add(new MdDirective(directive.Groups[1].Value.ToLowerInvariant(), directive.Groups[2].Value.Trim(), lineAttrs));
                listIndents.Clear();
                continue;
            }

            if (Rule().IsMatch(content))
            {
                blocks.Add(new MdRule(lineAttrs));
                listIndents.Clear();
                continue;
            }

            if (Heading().Match(content) is { Success: true } heading)
            {
                var text = heading.Groups[2].Value.TrimEnd('#').TrimEnd();
                blocks.Add(new MdPara(MdParaKind.Heading, heading.Groups[1].Length, Inline(text), lineAttrs));
                listIndents.Clear();
                continue;
            }

            if (content.StartsWith('>'))
            {
                blocks.Add(new MdPara(MdParaKind.Quote, 0, Inline(content.TrimStart('>').TrimStart()), lineAttrs));
                listIndents.Clear();
                continue;
            }

            if (Caption().Match(content) is { Success: true } caption)
            {
                blocks.Add(new MdPara(MdParaKind.Caption, 0, Inline(caption.Groups[2].Value), lineAttrs, caption.Groups[1].Value));
                listIndents.Clear();
                continue;
            }

            var indentWidth = raw.Length - raw.TrimStart().Length;
            if (ListItem().Match(content) is { Success: true } item)
            {
                var level = ListLevel(listIndents, indentWidth);
                var numbered = char.IsDigit(item.Groups[1].Value[0]);
                var text = item.Groups[2].Value;
                if (TaskBox().Match(text) is { Success: true } box)
                {
                    text = (box.Groups[1].Value.Trim().Length > 0 ? "☒ " : "☐ ") + text[box.Length..];
                }

                var attrs = lineAttrs;
                if (numbered && item.Groups[1].Value.TrimEnd('.', ')') is var start && start != "1" && !attrs.Has("start"))
                {
                    // "3. xxx" 开始的列表从 3 编起
                    attrs = new MdAttrs([.. attrs.Values, new("start", start)], attrs.Id, false);
                }

                blocks.Add(new MdPara(numbered ? MdParaKind.Numbered : MdParaKind.Bullet, level, Inline(text), attrs));
                continue;
            }

            // 列表项下面缩进的续行
            if (listIndents.Count > 0 && indentWidth > listIndents[0])
            {
                blocks.Add(new MdPara(MdParaKind.ListContinue, ListLevel(listIndents, indentWidth, push: false), Inline(content), lineAttrs));
                continue;
            }

            listIndents.Clear();
            if (content == "\\" || content.Equals("<br>", StringComparison.OrdinalIgnoreCase))
            {
                blocks.Add(new MdPara(MdParaKind.Normal, 0, [], lineAttrs));
                continue;
            }

            blocks.Add(new MdPara(MdParaKind.Normal, 0, Inline(content), lineAttrs));
        }

        return blocks;
    }

    private static string TrimIndent(string line, int indent)
    {
        var i = 0;
        while (i < indent && i < line.Length && line[i] == ' ')
        {
            i++;
        }

        return line[i..];
    }

    /// <summary>按缩进宽度推算列表级别：比上一级缩进多就进一级，回到某级的缩进就回到那一级。</summary>
    private static int ListLevel(List<int> indents, int width, bool push = true)
    {
        while (indents.Count > 0 && width < indents[^1])
        {
            indents.RemoveAt(indents.Count - 1);
        }

        if (indents.Count == 0 || width > indents[^1])
        {
            if (!push)
            {
                return Math.Max(indents.Count - 1, 0);
            }

            indents.Add(width);
        }

        return Math.Min(indents.Count - 1, 8);
    }

    private static (MdMath? Math, int LastLine) ReadMath(string[] lines, int start)
    {
        var first = lines[start].Trim();
        var (body, attrs) = SplitAttrs(first);
        if (body.Length > 4 && ClosingMath().Match(body[2..]) is { Success: true } single)
        {
            return (Equation(single.Groups[1].Value, single.Groups[2].Value, attrs), start);
        }

        if (body != "$$" && !body.StartsWith("$$", StringComparison.Ordinal))
        {
            return (null, start);
        }

        var latex = new StringBuilder(body[2..]);
        for (var i = start + 1; i < lines.Length; i++)
        {
            var (text, closingAttrs) = SplitAttrs(lines[i].Trim());
            if (ClosingMath().Match(text) is { Success: true } closing)
            {
                latex.Append(' ').Append(closing.Groups[1].Value);
                return (Equation(latex.ToString(), closing.Groups[2].Value, closingAttrs.IsEmpty ? attrs : closingAttrs), i);
            }

            latex.Append(' ').Append(lines[i].Trim());
        }

        return (null, start);
    }

    /// <summary>公式编号的三种写法：$$…$$ (1)、LaTeX 的 \tag{1}、Word 的 #(1)。编号原样保留括号，\tag{1} 补成 (1)。</summary>
    private static MdMath Equation(string latex, string trailing, MdAttrs attrs)
    {
        latex = latex.Trim();
        var number = trailing.Trim() is { Length: > 0 } t ? t : null;
        if (TagNumber().Match(latex) is { Success: true } tag)
        {
            number ??= tag.Groups[1].Value == "*" ? tag.Groups[2].Value : $"({tag.Groups[2].Value})";
            latex = latex.Remove(tag.Index, tag.Length).Trim();
        }
        else if (HashNumber().Match(latex) is { Success: true } hash)
        {
            number ??= hash.Groups[1].Value;
            latex = latex[..hash.Index].Trim();
        }

        return new MdMath(latex, attrs, number);
    }

    // 收尾的 $$，后面可以跟一个括号里的编号：…$$ (1)、…$$ （2-1）、…$$ [3]
    [GeneratedRegex(@"^(.*)\$\$\s*([(（\[].*[)）\]])?$")]
    private static partial Regex ClosingMath();

    [GeneratedRegex(@"\\tag(\*?)\{([^{}]*)\}")]
    private static partial Regex TagNumber();

    [GeneratedRegex(@"\\?#\s*([(（\[].*[)）\]])\s*$")]
    private static partial Regex HashNumber();

    private static bool IsTableSeparator(string line) => TableSeparator().IsMatch(line.Trim());

    private static int ReadTable(string[] lines, int start, List<MdBlock> blocks)
    {
        var aligns = SplitRow(lines[start + 1]).Select(c =>
        {
            var cell = c.Trim();
            return cell.StartsWith(':') && cell.EndsWith(':') ? "center" : cell.EndsWith(':') ? "right" : cell.StartsWith(':') ? "left" : null;
        }).ToList();

        var rows = new List<List<MdCell>> { ParseRow(lines[start]) };
        var i = start + 2;
        for (; i < lines.Length && lines[i].Trim().StartsWith('|'); i++)
        {
            rows.Add(ParseRow(lines[i]));
        }

        // 紧跟在表格后面的 {…} 是表格属性
        var attrs = MdAttrs.None;
        if (i < lines.Length && lines[i].Trim() is var next && next.StartsWith('{') && next.EndsWith('}') &&
            MdAttrs.Parse(next[1..^1], inline: false) is { } parsed)
        {
            attrs = parsed;
            i++;
        }

        blocks.Add(new MdTable(rows, aligns, attrs));
        return i - 1;
    }

    private static List<MdCell> ParseRow(string line) => SplitRow(line).Select(raw =>
    {
        var cell = raw.Trim();
        if (cell == "<")
        {
            return new MdCell([], MergeLeft: true, MergeUp: false);
        }

        if (cell == "^")
        {
            return new MdCell([], MergeLeft: false, MergeUp: true);
        }

        var paragraphs = BrTag().Split(cell).Select(p => Inline(p.Trim())).ToList();
        return new MdCell(paragraphs, false, false);
    }).ToList();

    /// <summary>按未转义的 | 切分表格行，去掉首尾的空格子。</summary>
    private static List<string> SplitRow(string line)
    {
        var text = line.Trim();
        var cells = new List<string>();
        var current = new StringBuilder();
        var code = false;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c == '\\' && i + 1 < text.Length && text[i + 1] == '|')
            {
                current.Append('|');
                i++;
            }
            else if (c == '`')
            {
                code = !code;
                current.Append(c);
            }
            else if (c == '|' && !code)
            {
                cells.Add(current.ToString());
                current.Clear();
            }
            else
            {
                current.Append(c);
            }
        }

        cells.Add(current.ToString());
        if (cells.Count > 0 && cells[0].Trim().Length == 0)
        {
            cells.RemoveAt(0);
        }

        if (cells.Count > 0 && cells[^1].Trim().Length == 0)
        {
            cells.RemoveAt(cells.Count - 1);
        }

        return cells;
    }

    /// <summary>拆出行尾的 {…} 属性；不是合法属性时整行都是正文。</summary>
    public static (string Content, MdAttrs Attrs) SplitAttrs(string line)
    {
        if (!line.EndsWith('}'))
        {
            return (line, MdAttrs.None);
        }

        var open = FindAttrOpen(line);
        if (open <= 0)
        {
            return (line, MdAttrs.None);
        }

        // 紧跟在 ] 或 ) 后面的是行内的 [文字]{…}、![图](路径){…}，不是段落属性
        if (line[open - 1] is ']' or ')')
        {
            return (line, MdAttrs.None);
        }

        var attrs = MdAttrs.Parse(line[(open + 1)..^1], inline: false);
        return attrs == null ? (line, MdAttrs.None) : (line[..open].TrimEnd(), attrs);
    }

    private static int FindAttrOpen(string line)
    {
        var inQuote = false;
        for (var i = line.Length - 2; i >= 0; i--)
        {
            if (line[i] == '"')
            {
                inQuote = !inQuote;
            }
            else if (line[i] == '{' && !inQuote)
            {
                return i;
            }
            else if (line[i] == '}' && !inQuote)
            {
                return -1;
            }
        }

        return -1;
    }

    public static List<MdInline> Inline(string text) => new InlineParser(text).Parse(MdStyle.Plain);

    [GeneratedRegex(@"^\[\[(pagebreak|columnbreak|section|sectionbreak|toc)(?:[ :]+([^\]]*))?\]\]$", RegexOptions.IgnoreCase)]
    private static partial Regex Directive();

    [GeneratedRegex(@"^(?:-{3,}|\*{3,}|_{3,})$")]
    private static partial Regex Rule();

    [GeneratedRegex(@"^(#{1,9})\s+(.*)$")]
    private static partial Regex Heading();

    [GeneratedRegex(@"^\[\[caption[ :]+([^\]]+)\]\]\s*(.*)$", RegexOptions.IgnoreCase)]
    private static partial Regex Caption();

    [GeneratedRegex(@"^([-*+•]|\d{1,3}[.)])\s+(.*)$")]
    private static partial Regex ListItem();

    [GeneratedRegex(@"^\[([ xX])\]\s+")]
    private static partial Regex TaskBox();

    [GeneratedRegex(@"^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?$")]
    private static partial Regex TableSeparator();

    [GeneratedRegex(@"<br\s*/?>", RegexOptions.IgnoreCase)]
    private static partial Regex BrTag();
}
