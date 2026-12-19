using System.Globalization;
using System.Text.RegularExpressions;
using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>定位结果。Block：整段（或整表）为单位；否则是段落内的一段文字。</summary>
internal sealed record Target(Word.Range Range, bool Block, string Label);

/// <summary>
/// 位置写法（工具参数 location / at 共用）：
/// start | end | all | selection | p:12 | p:12-15 | heading:标题文字 | under:标题文字（标题及其下属内容）| table:2 |
/// table:2/cell:3,1 | table:2/row:3 | bookmark:名称 | text:"要找的文字"（可加 #2 取第 2 处、#all 全部）| chars:100-200 |
/// image:1 | chart:1 | equation:1 | comment:1 | footnote:1 | endnote:1 | header:1 | footer:1/first | textbox:名称。
/// 用 / 在范围内再找文字：p:5/text:"foo"、under:第二章/text:"bar"#all。
/// </summary>
internal sealed partial class Locator(Word.Document document)
{
    public const string Syntax =
        "start | end | all | selection | p:12 | p:12-15 | p:3,7,9-11 (several; also table:1,3) | heading:<text> | under:<heading text> (heading plus everything under it) | table:2 | " +
        "table:2/cell:3,1 | table:2/row:3 | bookmark:<name> | text:\"<exact text>\" (add #2 for the 2nd match, #all for every match) | " +
        "chars:100-200 | image:1 | chart:1 | equation:1 | comment:1 | footnote:1 | endnote:1 | header:1 | footer:1/first | textbox:<name>. " +
        "Narrow with '/': p:5/text:\"foo\", under:Results/text:\"bar\"#all, table:1/cell:1,1/p:2 (2nd paragraph inside that cell).";

    private DocModel? _model;

    public DocModel Model => _model ??= Wd.Read(document);

    public Target Resolve(string spec)
    {
        var all = ResolveAll(spec);
        return all.Count switch
        {
            0 => throw new McpException($"Nothing found at '{spec}'."),
            1 => all[0],
            // 以前悄悄只取第一处，模型以为全改了
            _ => throw new McpException($"'{spec}' names {all.Count} places, but this parameter takes one location; call the tool once per place."),
        };
    }

    // 可以用逗号列出多个的编号类位置
    private static readonly HashSet<string> NumberedKinds = ["p", "para", "paragraph", "paragraphs", "table", "image", "chart", "equation", "comment", "footnote", "endnote"];

    /// <summary>解析位置；text:"…"#all 时返回全部匹配。</summary>
    public List<Target> ResolveAll(string spec)
    {
        spec = spec.Trim();
        if (spec.Length == 0)
        {
            throw new McpException("Empty location. Use: " + Syntax);
        }

        var parts = SplitPath(spec);
        // 顶层的 text:"…"#all 本身就可能是多处
        var (kind, arg) = Split(parts[0]);
        var targets = kind == "text"
            ? Text(document.Content, arg).ToList()
            : NumberedKinds.Contains(kind) && arg.Contains(',')
                // 编号类位置可以列多个：p:3,7-9、table:1,3（标题、文字里可能本来就有逗号，不拆）
                ? arg.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Select(item => Root($"{kind}:{item}")).ToList()
                : [Root(parts[0])];
        foreach (var part in parts.Skip(1))
        {
            targets = targets.SelectMany(t => Narrow(t, part)).ToList();
            if (targets.Count == 0)
            {
                throw new McpException($"Nothing matches '{part}' inside the earlier part of '{spec}'.");
            }
        }

        return targets;
    }

    // 按 / 切分，引号里的 / 不算
    private static List<string> SplitPath(string spec)
    {
        var parts = new List<string>();
        var start = 0;
        var quoted = false;
        for (var i = 0; i < spec.Length; i++)
        {
            if (spec[i] == '"')
            {
                quoted = !quoted;
            }
            else if (spec[i] == '/' && !quoted)
            {
                parts.Add(spec[start..i].Trim());
                start = i + 1;
            }
        }

        parts.Add(spec[start..].Trim());
        return parts;
    }

    private Target Root(string part)
    {
        var (kind, arg) = Split(part);
        switch (kind)
        {
            case "start":
                return new Target(document.Range(0, 0), true, "start of document");
            case "end":
                var end = document.Content;
                end.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                return new Target(end, true, "end of document");
            case "all" or "document" or "body":
                return new Target(document.Content, true, "whole document");
            case "selection":
                return Selection();
            case "p" or "para" or "paragraph" or "paragraphs":
                return Paragraphs(arg);
            case "heading":
                return Heading(arg, under: false);
            case "under" or "section-of":
                return Heading(arg, under: true);
            case "table":
                var table = Wd.Table(document, Number(arg, "table"));
                return new Target(table.Range, true, $"table {arg}");
            case "bookmark":
                var name = Unquote(arg);
                if (!document.Bookmarks.Exists(name))
                {
                    throw new McpException($"Bookmark '{name}' does not exist.");
                }

                var bookmark = document.Bookmarks[name].Range;
                return new Target(bookmark, IsWholeParagraphs(bookmark), $"bookmark {name}");
            case "text":
                return Text(document.Content, arg).First();
            case "chars" or "range":
                var (from, to) = Pair(arg, "chars");
                return new Target(document.Range(from, to), false, $"chars {from}-{to}");
            case "image" or "picture":
                // 和 read_document 的 [[image N]] 一样只数图片
                var index = Number(arg, "image");
                var (picture, floatingPicture, _) = Pictures.Find(document, index);
                return picture != null
                    ? new Target(picture.Range, false, $"image {index}")
                    : new Target(floatingPicture!.Anchor, false, $"image {index} (floating; this is its anchor paragraph)");
            case "chart":
                return Chart(Number(arg, "chart"));
            case "equation" or "math":
                var number = Number(arg, "equation");
                if (number < 1 || number > document.OMaths.Count)
                {
                    throw new McpException($"Equation {number} does not exist; the document has {document.OMaths.Count}.");
                }

                return new Target(document.OMaths[number].Range, false, $"equation {number}");
            case "comment":
                var comment = Number(arg, "comment");
                if (comment < 1 || comment > document.Comments.Count)
                {
                    throw new McpException($"Comment {comment} does not exist; the document has {document.Comments.Count}.");
                }

                return new Target(document.Comments[comment].Scope, false, $"text of comment {comment}");
            case "footnote" or "endnote":
                var note = Number(arg, kind);
                var range = kind == "footnote"
                    ? (note >= 1 && note <= document.Footnotes.Count ? document.Footnotes[note].Range : null)
                    : (note >= 1 && note <= document.Endnotes.Count ? document.Endnotes[note].Range : null);
                return new Target(range ?? throw new McpException($"{kind} {note} does not exist."), true, $"{kind} {note}");
            case "header" or "footer":
                return HeaderFooter(kind, arg);
            case "textbox" or "shape":
                return TextBox(Unquote(arg));
            default:
                if (int.TryParse(part, out var bare))
                {
                    return Paragraphs(bare.ToString(CultureInfo.InvariantCulture));
                }

                throw new McpException($"Unknown location '{part}'. Use: " + Syntax);
        }
    }

    private IEnumerable<Target> Narrow(Target scope, string part)
    {
        var (kind, arg) = Split(part);
        switch (kind)
        {
            case "text":
                return Text(scope.Range, arg);
            case "cell" when scope.Range.Tables.Count > 0:
                var table = scope.Range.Tables[1];
                var (row, column) = Pair(arg, "cell", ',');
                var cell = Wd.Try(() => table.Cell(row, column)) ?? throw new McpException($"Cell ({row},{column}) does not exist in {scope.Label}.");
                return [new Target(cell.Range, true, $"{scope.Label} cell ({row},{column})")];
            case "row" when scope.Range.Tables.Count > 0:
                var rows = scope.Range.Tables[1].Rows;
                var r = Number(arg, "row");
                return [new Target(Wd.Try(() => rows[r].Range) ?? throw new McpException($"Row {r} does not exist in {scope.Label}."), true, $"{scope.Label} row {r}")];
            case "p" or "paragraph":
                var paragraphs = scope.Range.Paragraphs;
                var n = Number(arg, "paragraph");
                if (n < 1 || n > paragraphs.Count)
                {
                    throw new McpException($"{scope.Label} has {paragraphs.Count} paragraphs.");
                }

                return [new Target(paragraphs[n].Range, true, $"{scope.Label} paragraph {n}")];
            default:
                throw new McpException($"'{part}' cannot be used after '/'. Use text:\"…\", cell:r,c, row:n or p:n.");
        }
    }

    private static (string Kind, string Arg) Split(string part)
    {
        var colon = part.IndexOf(':');
        if (colon < 0)
        {
            // p12 也认
            var match = ShortParagraph().Match(part);
            return match.Success ? ("p", match.Groups[1].Value) : (part.ToLowerInvariant(), "");
        }

        return (part[..colon].Trim().ToLowerInvariant(), part[(colon + 1)..].Trim());
    }

    private static int Number(string arg, string what) =>
        int.TryParse(arg, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n)
            ? n
            : throw new McpException($"Expected a number after '{what}:', got '{arg}'.");

    private static (int, int) Pair(string arg, string what, char separator = '-')
    {
        var bits = arg.Split(separator, StringSplitOptions.TrimEntries);
        if (bits.Length == 1 && int.TryParse(bits[0], out var single))
        {
            return (single, single);
        }

        if (bits.Length == 2 && int.TryParse(bits[0], out var a) && int.TryParse(bits[1], out var b))
        {
            return (a, b);
        }

        throw new McpException($"Expected '{what}:a{separator}b', got '{arg}'.");
    }

    private static string Unquote(string text)
    {
        var t = text.Trim();
        return t.Length >= 2 && t[0] == '"' && t[^1] == '"' ? t[1..^1].Replace("\\\"", "\"", StringComparison.Ordinal) : t;
    }

    private Target Paragraphs(string arg)
    {
        var (from, to) = Pair(arg, "p");
        if (to < from)
        {
            (from, to) = (to, from);
        }

        var first = Wd.Paragraph(document, from).Range;
        var last = to == from ? first : Wd.Paragraph(document, to).Range;
        return new Target(document.Range(first.Start, last.End), true, from == to ? $"paragraph {from}" : $"paragraphs {from}-{to}");
    }

    private Target Selection()
    {
        var selection = document.Application.Selection;
        if (!ReferenceEquals(Wd.Try(() => selection.Document), document) &&
            !string.Equals(Wd.Try(() => selection.Document.FullName), document.FullName, StringComparison.OrdinalIgnoreCase))
        {
            throw new McpException("The Word selection is in another document. Activate this document in Word, or pass its name as `document`.");
        }

        var range = selection.Range;
        return new Target(range, IsWholeParagraphs(range), range.Start == range.End ? $"cursor at {range.Start}" : $"selection {range.Start}-{range.End}");
    }

    private bool IsWholeParagraphs(Word.Range range)
    {
        if (range.Start == range.End)
        {
            return false;
        }

        var paragraphs = range.Paragraphs;
        return paragraphs.First.Range.Start == range.Start && paragraphs.Last.Range.End == range.End;
    }

    private Target Heading(string arg, bool under)
    {
        var query = Unquote(arg);
        var headings = Model.Paragraphs.Where(p => p.Heading != null).ToList();
        if (headings.Count == 0)
        {
            throw new McpException("The document has no headings.");
        }

        static string Normalize(string s) => Regex.Replace(s, @"\s+", " ").Trim();
        var q = Normalize(query);
        var match = headings.FirstOrDefault(h => Normalize(h.Text).Equals(q, StringComparison.OrdinalIgnoreCase))
            ?? headings.FirstOrDefault(h => (h.Number + " " + Normalize(h.Text)).Trim().Equals(q, StringComparison.OrdinalIgnoreCase))
            ?? headings.FirstOrDefault(h => Normalize(h.Text).StartsWith(q, StringComparison.OrdinalIgnoreCase))
            ?? headings.FirstOrDefault(h => Normalize(h.Text).Contains(q, StringComparison.OrdinalIgnoreCase))
            ?? throw new McpException($"No heading matches '{query}'. Headings: {string.Join(" | ", headings.Take(30).Select(h => h.Text))}");

        var start = Wd.Paragraph(document, match.Index).Range;
        if (!under)
        {
            return new Target(start, true, $"heading \"{match.Text}\" (p{match.Index})");
        }

        // 下属内容到下一个同级或更高级标题为止
        var next = Model.Paragraphs.FirstOrDefault(p => p.Index > match.Index && p.Heading != null && p.Heading <= match.Heading);
        var end = next != null ? Wd.Paragraph(document, next.Index).Range.Start : document.Content.End;
        var last = next != null ? next.Index - 1 : Model.ParagraphCount;
        return new Target(document.Range(start.Start, end), true, $"section \"{match.Text}\" (p{match.Index}-p{last})");
    }

    private IEnumerable<Target> Text(Word.Range scope, string arg)
    {
        var (query, occurrence) = ParseTextQuery(arg);
        var matches = Find(scope, query, matchCase: true);
        if (matches.Count == 0)
        {
            matches = Find(scope, query, matchCase: false);
        }

        if (matches.Count == 0)
        {
            throw new McpException($"Text \"{Wd.Truncate(query, 80)}\" not found{(scope.Start == 0 && scope.End == document.Content.End ? "" : " in that range")}.");
        }

        if (occurrence == 0)
        {
            return matches.Select((m, i) => new Target(m, false, $"\"{Wd.Truncate(query, 40)}\" #{i + 1}"));
        }

        if (occurrence > matches.Count)
        {
            throw new McpException($"Only {matches.Count} occurrence(s) of \"{Wd.Truncate(query, 80)}\".");
        }

        return [new Target(matches[occurrence - 1], false, $"\"{Wd.Truncate(query, 40)}\"{(matches.Count > 1 ? $" #{occurrence}" : "")}")];
    }

    /// <summary>text:"foo"#2 → ("foo", 2)；#all → 0。</summary>
    private static (string Query, int Occurrence) ParseTextQuery(string arg)
    {
        var text = arg.Trim();
        var occurrence = 1;
        var hash = text.LastIndexOf('#');
        if (hash > 0 && (text[..hash].EndsWith('"') || !text.StartsWith('"')))
        {
            var suffix = text[(hash + 1)..].Trim();
            if (suffix.Equals("all", StringComparison.OrdinalIgnoreCase))
            {
                occurrence = 0;
                text = text[..hash];
            }
            else if (int.TryParse(suffix, out var n) && n > 0)
            {
                occurrence = n;
                text = text[..hash];
            }
        }

        var query = Unquote(text);
        return query.Length == 0 ? throw new McpException("text: needs something to find, e.g. text:\"quarterly results\".") : (query, occurrence);
    }

    /// <summary>在范围内逐个查找字面文字（Word 的查找，^ 已转义）。超过 255 字符时先找开头再核对全文。</summary>
    public List<Word.Range> Find(Word.Range scope, string text, bool matchCase, bool wholeWord = false, bool wildcards = false, int limit = 500)
    {
        var results = new List<Word.Range>();
        var probe = text.Length > 255 ? text[..255] : text;
        var findText = wildcards ? probe : probe.Replace("^", "^^", StringComparison.Ordinal);
        var range = scope.Duplicate;
        var scopeEnd = scope.End;
        var find = range.Find;
        find.ClearFormatting();
        find.Text = findText;
        find.MatchCase = matchCase;
        find.MatchWholeWord = wholeWord && !wildcards;
        find.MatchWildcards = wildcards;
        find.Forward = true;
        find.Wrap = Word.WdFindWrap.wdFindStop;
        find.Format = false;
        while (results.Count < limit && find.Execute() && range.End <= scopeEnd && range.Start >= scope.Start)
        {
            var found = range.Duplicate;
            if (text.Length > 255)
            {
                found.End = Math.Min(found.Start + text.Length, document.Content.End);
                if (!string.Equals(found.Text, text, matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase))
                {
                    range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    continue;
                }
            }

            results.Add(found);
            if (range.End == range.Start)
            {
                break;
            }

            range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
        }

        return results;
    }

    private Target Chart(int number)
    {
        // 和 read_document 一样按文档顺序数（含新式图表和浮动图表）
        var chart = Charts.ChartRef.Find(document, number);
        return chart.Inline != null ? new Target(chart.Inline.Range, false, $"chart {number}")
            : chart.Floating != null ? new Target(chart.Floating.Anchor, false, $"chart {number} (floating; this is its anchor paragraph)")
            : new Target(chart.Paragraph, true, $"chart {number} (its paragraph)");
    }

    private Target HeaderFooter(string kind, string arg)
    {
        var bits = arg.Split('/', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        var section = bits.Length > 0 && int.TryParse(bits[0], out var s) ? s : 1;
        var which = bits.Length > 1 ? bits[1].ToLowerInvariant() : bits.Length == 1 && !int.TryParse(bits[0], out _) ? bits[0].ToLowerInvariant() : "primary";
        if (section < 1 || section > document.Sections.Count)
        {
            throw new McpException($"Section {section} does not exist; the document has {document.Sections.Count}.");
        }

        var index = which switch
        {
            "first" or "firstpage" => Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
            "even" or "evenpages" => Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages,
            _ => Word.WdHeaderFooterIndex.wdHeaderFooterPrimary,
        };
        var sec = document.Sections[section];
        var hf = kind == "header" ? sec.Headers[index] : sec.Footers[index];
        return new Target(hf.Range, true, $"{kind} of section {section} ({which})");
    }

    private Target TextBox(string name)
    {
        foreach (Word.Shape shape in document.Shapes)
        {
            if (string.Equals(shape.Name, name, StringComparison.OrdinalIgnoreCase) && Wd.Try(() => shape.TextFrame.TextRange) != null)
            {
                return new Target(shape.TextFrame.TextRange, true, $"text box '{shape.Name}'");
            }
        }

        throw new McpException($"No text box named '{name}'. Call list_objects to see shape names.");
    }

    [GeneratedRegex(@"^p(\d+(?:-\d+)?)$", RegexOptions.IgnoreCase)]
    private static partial Regex ShortParagraph();
}
