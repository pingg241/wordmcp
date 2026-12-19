using System.Text;
using System.Text.RegularExpressions;

namespace WordMcp.OpenXml;

/// <summary>
/// 把 <see cref="DocModel"/> 渲染成轻量 markdown。带标签时每段一行、行首是 [p段落号]，方便模型按段落号定位；
/// 不带标签时是普通 markdown（段落之间空一行），用于另存为 .md。
/// </summary>
internal static partial class MarkdownExport
{
    public sealed record Options(int From = 1, int To = int.MaxValue, int MaxChars = 40_000, bool Tags = true);

    public sealed record Result(string Text, int First, int Last, bool Truncated);

    public static Result Render(DocModel model, Options options)
    {
        var text = new StringBuilder();
        int? first = null;
        var last = 0;
        var truncated = false;
        var separator = options.Tags ? "\n" : "\n\n";

        var blocks = model.Blocks;
        for (var b = 0; b < blocks.Count; b++)
        {
            string? piece = null;
            int start, end;
            switch (blocks[b])
            {
                case Para { Code: true } code:
                    // 连续的代码行（中间可以夹着有底纹的空行）合成一个代码块
                    var lines = new List<Para> { code };
                    while (b + 1 < blocks.Count && blocks[b + 1] is Para next && (next.Code || next.IsEmpty && next.Shaded))
                    {
                        lines.Add(next);
                        b++;
                    }

                    start = code.Index;
                    end = lines[^1].Index;
                    if (end >= options.From && start <= options.To)
                    {
                        piece = CodeBlock(lines, options.Tags);
                    }

                    break;
                case Para para:
                    start = end = para.Index;
                    if (para.Index >= options.From && para.Index <= options.To && (options.Tags || !para.IsEmpty))
                    {
                        piece = Line(para, options.Tags);
                    }

                    break;
                case TableBlock table:
                    start = table.First;
                    end = table.Last;
                    if (table.Last >= options.From && table.First <= options.To)
                    {
                        piece = Table(table, options.Tags);
                    }

                    break;
                default:
                    continue;
            }

            if (piece == null)
            {
                continue;
            }

            if (text.Length > 0 && text.Length + piece.Length > options.MaxChars)
            {
                truncated = true;
                break;
            }

            if (text.Length > 0)
            {
                text.Append(separator);
            }

            text.Append(piece);
            first ??= start;
            last = end;
        }

        return new Result(text.ToString(), first ?? 0, last, truncated);
    }

    public static string Line(Para para, bool tags)
    {
        var line = new StringBuilder();
        if (tags)
        {
            line.Append("[p").Append(para.Index);
            if (para.Number != null && !PlainNumber(para))
            {
                line.Append(" num=").Append(para.Number);
            }

            if (para.FieldStart != null)
            {
                // 跨段的域（目录等）只标关键字，结果就是后面这些段落
                line.Append(" field=").Append(para.FieldStart.Split(' ', 2)[0]);
            }

            line.Append(']');
            if (!para.IsEmpty || para.SectionBreak != null)
            {
                line.Append(' ');
            }
        }

        line.Append(Prefix(para));
        line.Append(para.Markdown);
        var attrs = new List<string>();
        if (para.Bookmark != null)
        {
            attrs.Add("#" + para.Bookmark);
        }

        if (!IsImpliedStyle(para))
        {
            attrs.Add($"style=\"{para.Style}\"");
        }

        // 公式段落居中是默认的，不标
        if (para.Align != null && !(para.Align == "center" && para.Markdown.StartsWith("$$", StringComparison.Ordinal)))
        {
            attrs.Add($"align={para.Align}");
        }

        if (para.Layout != null)
        {
            attrs.Add(para.Layout);
        }

        if (attrs.Count > 0)
        {
            line.Append(" {").Append(string.Join(' ', attrs)).Append('}');
        }

        if (para.SectionBreak != null)
        {
            line.Append(para.IsEmpty && attrs.Count == 0 ? "" : " ").Append("[[section ").Append(para.SectionBreak).Append("]]");
        }

        return line.ToString();
    }

    private static string CodeBlock(List<Para> lines, bool tags)
    {
        var text = new StringBuilder();
        if (tags)
        {
            text.Append($"[p{lines[0].Index}–p{lines[^1].Index} code]").Append('\n');
        }

        text.Append("```").Append('\n');
        foreach (var line in lines)
        {
            text.Append(line.Text).Append('\n');
        }

        return text.Append("```").ToString();
    }

    private static string Prefix(Para para)
    {
        if (para.Heading is { } level)
        {
            return new string('#', level) + " ";
        }

        if (para.Bullet is { } bullet)
        {
            // 普通的 1. 2. 3. 直接写真实的号（写回去也对：列表从第一项的号开始）；其它格式（第一条、(1)、a.）写 1. 再用 num= 标出显示的号
            return new string(' ', para.ListLevel * 2) + (bullet ? "- " : PlainNumber(para) ? para.Number + " " : "1. ");
        }

        return IsQuote(para) ? "> " : "";
    }

    private static bool PlainNumber(Para para) => para.Bullet == false && para.Number is { } number && PlainMarker().IsMatch(number);

    [GeneratedRegex(@"^\d{1,3}[.)]$")]
    private static partial Regex PlainMarker();

    // 样式由前缀就能看出来时不再标：正文、与级别相符的标题样式、列表段落
    private static bool IsQuote(Para para) => para.Heading == null && para.Bullet == null && para.Style.Equals("Quote", StringComparison.OrdinalIgnoreCase);

    private static bool IsImpliedStyle(Para para) =>
        para.Style.Equals("Normal", StringComparison.OrdinalIgnoreCase) || IsQuote(para) ||
        para.Heading is { } level && para.Style.Equals($"Heading {level}", StringComparison.OrdinalIgnoreCase) ||
        para.Bullet != null && para.Style.Equals("List Paragraph", StringComparison.OrdinalIgnoreCase);

    public static string Table(TableBlock table, bool tags)
    {
        var text = new StringBuilder();
        var columns = Math.Max(table.Columns, 1);
        if (tags)
        {
            text.Append($"[table {table.Number}: p{table.First}–p{table.Last}, {table.Rows.Count} rows × {columns} cols");
            if (table.Style != null)
            {
                text.Append($", style \"{table.Style}\"");
            }

            if (table.Borders != null)
            {
                text.Append($", borders {table.Borders}");
            }

            text.Append("]\n");
        }

        for (var r = 0; r < table.Rows.Count; r++)
        {
            var cells = new List<string>();
            foreach (var cell in table.Rows[r])
            {
                cells.Add(cell.VMerge == "continue" ? "^" : CellText(cell));
                for (var s = 1; s < cell.Span; s++)
                {
                    cells.Add("<");
                }
            }

            while (cells.Count < columns)
            {
                cells.Add("");
            }

            text.Append("| ").Append(string.Join(" | ", cells)).Append(" |\n");
            if (r == 0)
            {
                text.Append('|').Append(string.Concat(Enumerable.Repeat(" --- |", columns))).Append('\n');
            }
        }

        return text.ToString().TrimEnd('\n');
    }

    private static string CellText(Cell cell)
    {
        var parts = new List<string>();
        foreach (var block in cell.Blocks)
        {
            switch (block)
            {
                case Para para:
                    var content = Prefix(para).TrimStart() + para.Markdown;
                    if (content.Length > 0 || parts.Count > 0)
                    {
                        parts.Add(content);
                    }

                    break;
                case TableBlock nested:
                    parts.Add($"[[table {nested.Rows.Count}×{nested.Columns}]]");
                    break;
            }
        }

        // 末尾的空段落只是占位，不输出
        while (parts.Count > 0 && parts[^1].Length == 0)
        {
            parts.RemoveAt(parts.Count - 1);
        }

        return string.Join("<br>", parts).Replace("|", "\\|", StringComparison.Ordinal);
    }
}
