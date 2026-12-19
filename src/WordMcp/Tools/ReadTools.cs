using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using ModelContextProtocol.Server;
using WordMcp.OpenXml;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class ReadTools(WordSession word)
{
    [McpServerTool(Name = "read_document", ReadOnly = true)]
    [Description("Read document content as markdown, one paragraph per line tagged [p12] with its paragraph number (num=… shows automatic numbering). " +
        "Tables are shown whole as markdown tables with their paragraph span. Long documents are paged: continue with `from`. " +
        "Pass `location` to read headers, footers, footnotes, comments or text boxes (paragraph numbers are then relative to that part).")]
    public Task<string> ReadDocument(
        [Description("First paragraph to show.")] int from = 1,
        [Description("Last paragraph to show; default as many as fit in maxChars.")] int? to = null,
        [Description("Instead of from/to, read this location (p:5-20, under:<heading>, table:2, header:1, footnote:3 …).")] string? location = null,
        [Description("Stop after about this many characters.")] int maxChars = 30000,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var header = new StringBuilder();
            DocModel model;
            int first = from, last = to ?? int.MaxValue;
            if (location != null && Regex.Match(location, @"^\s*p:\s*(\d+)\s*(?:-\s*(\d+))?\s*$", RegexOptions.IgnoreCase) is { Success: true } span)
            {
                // 只是读，范围超出末尾不算错（文档只有 34 段时读 p:26-40），有多少显示多少
                first = int.Parse(span.Groups[1].Value, CultureInfo.InvariantCulture);
                last = span.Groups[2].Success ? int.Parse(span.Groups[2].Value, CultureInfo.InvariantCulture) : first;
                header.Append($"p:{first}{(last != first ? $"-{last}" : "")}: ");
            }
            else if (location != null)
            {
                var target = new Locator(d).Resolve(location);
                if (target.Range.StoryType != Word.WdStoryType.wdMainTextStory)
                {
                    // 其他故事单独取 XML，段落号从 1 开始
                    model = DocReader.Read(FlatOpc.Parse(target.Range.WordOpenXML));
                    var story = MarkdownExport.Render(model, new MarkdownExport.Options(MaxChars: maxChars));
                    return $"{target.Label} (paragraph numbers are relative to it):\n{story.Text}";
                }

                (first, last) = Wd.ParagraphSpan(d, target.Range);
                header.Append($"{target.Label}: ");
            }

            model = Wd.Read(d);
            var result = MarkdownExport.Render(model, new MarkdownExport.Options(first, last, maxChars));
            header.Append($"\"{Wd.Name(d)}\" has {model.ParagraphCount} paragraphs");
            if (result.First > 0)
            {
                header.Append($"; showing p{result.First}–p{result.Last}");
            }

            if (result.Truncated || (to == null && location == null && result.Last < model.ParagraphCount && result.Last > 0))
            {
                header.Append($" (more: call again with from={result.Last + 1})");
            }

            header.Append('.');
            if (Regex.IsMatch(result.Text, @"^\[p\d+\] #", RegexOptions.Multiline))
            {
                // 模型常把读回来的 "# 标题" 当成没解析的 markdown 原文
                header.Append(" Text is markdown, as in insert_content: \"# …\" is a paragraph in the Heading 1 style, not literal '#'.");
            }

            if (Regex.IsMatch(result.Text, @"^\[p\d+ num=", RegexOptions.Multiline))
            {
                // 模型会怀疑 "[p19 num=第三条] 1. 租金" 里的 "1. " 是不是打进去的字，去用 com_invoke 查
                header.Append(" List markers (\"1. \", \"- \") are Word's automatic numbering, not typed text; num= is the number Word displays.");
            }

            var count = d.Paragraphs.Count;
            if (count != model.ParagraphCount)
            {
                header.Append($" Note: Word counts {count} paragraphs, paragraph numbers here may be off by a few in places.");
            }

            return result.Text.Length == 0 ? header + "\n(no content in that range)" : $"{header}\n{result.Text}";
        }, cancellationToken);

    // 有的 MCP 客户端不把服务说明交给模型，这里让模型自己取
    [McpServerTool(Name = "get_guide", ReadOnly = true)]
    [Description("How to use this Word server: units, paragraph numbering, location syntax, the markdown notation for content, styles, tables, charts, " +
        "layout and review tools. Read it once before working on a document if you have not seen these server instructions.")]
    public static string GetGuide() => Instructions.Text;

    [McpServerTool(Name = "get_outline", ReadOnly = true)]
    [Description("The document's structure: headings (level, paragraph number, numbering, page), tables, images, charts, equations, sections. Start here (read get_guide once first if you have not seen this server's instructions).")]
    public Task<string> GetOutline(
        [Description("Include the page number of each heading (slower on long documents).")] bool pages = true,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var model = Wd.Read(d);
            var text = new StringBuilder();
            var pageCount = d.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
            text.AppendLine($"\"{Wd.Name(d)}\": {pageCount} pages, {model.ParagraphCount} paragraphs, {d.Sections.Count} section(s).");

            var headings = model.Paragraphs.Where(p => p.Heading != null).ToList();
            var withPages = pages && headings.Count <= 150;
            if (headings.Count == 0)
            {
                text.AppendLine("No headings (no paragraphs use Heading styles or outline levels).");
            }
            else
            {
                text.AppendLine("Headings:");
                foreach (var h in headings)
                {
                    var page = withPages ? Wd.Try(() => (int)Wd.Paragraph(d, h.Index).Range.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber]) : 0;
                    text.Append(new string(' ', (h.Heading!.Value - 1) * 2)).Append(new string('#', h.Heading.Value)).Append(' ');
                    if (h.Number != null)
                    {
                        text.Append(h.Number).Append(' ');
                    }

                    text.Append(Wd.Truncate(h.Text, 120)).Append($"  (p{h.Index}");
                    if (page > 0)
                    {
                        text.Append($", page {page}");
                    }

                    text.AppendLine(")");
                }
            }

            if (model.Tables.Count > 0)
            {
                text.AppendLine("Tables:");
                foreach (var t in model.Tables)
                {
                    var firstRow = string.Join(" | ", t.Rows.FirstOrDefault()?.Select(c => CellText(c)) ?? []);
                    text.AppendLine($"  table {t.Number}: p{t.First}–p{t.Last}, {t.Rows.Count}×{t.Columns}{(t.Style != null ? $", style \"{t.Style}\"" : "")}: {Wd.Truncate(firstRow, 100)}");
                }
            }

            var objects = model.Objects.Where(o => o.Kind != "equation").ToList();
            if (objects.Count > 0)
            {
                text.AppendLine("Objects:");
                foreach (var o in objects)
                {
                    // 图片、图表按编号定位（image:N / chart:N），浮动的形状、文本框按名称（shape:名称）
                    var name = o.Kind is "image" or "chart"
                        ? $"{o.Kind}:{o.Number}{(o.Floating ? $" (floating \"{o.Name}\")" : "")}"
                        : o.Floating ? $"{o.Kind} shape:{o.Name}" : $"{o.Kind} {o.Number}";
                    var size = o.Width != null ? $", {o.Width}×{o.Height}pt" : "";
                    text.AppendLine($"  {name} at p{o.Paragraph}{size}{(o.Detail != null ? ", " + o.Detail : "")}{(o.Description != null ? $", alt \"{Wd.Truncate(o.Description, 60)}\"" : "")}");
                }
            }

            var equations = model.Objects.Where(o => o.Kind == "equation").ToList();
            if (equations.Count > 0)
            {
                text.AppendLine($"Equations: {equations.Count} (paragraphs {string.Join(", ", equations.Select(e => "p" + e.Paragraph).Distinct().Take(30))})");
            }

            var breaks = model.Paragraphs.Where(p => p.SectionBreak != null).ToList();
            if (breaks.Count > 0)
            {
                text.AppendLine($"Section breaks: {string.Join(", ", breaks.Select(b => $"after p{b.Index} ({b.SectionBreak})"))}");
            }

            var counts = new List<string>();
            if (d.Comments.Count > 0)
            {
                counts.Add($"{d.Comments.Count} comments");
            }

            if (d.Revisions.Count > 0)
            {
                counts.Add($"{d.Revisions.Count} tracked changes");
            }

            if (d.Footnotes.Count > 0)
            {
                counts.Add($"{d.Footnotes.Count} footnotes");
            }

            if (d.TablesOfContents.Count > 0)
            {
                counts.Add($"{d.TablesOfContents.Count} table(s) of contents");
            }

            if (counts.Count > 0)
            {
                text.AppendLine("Also: " + string.Join(", ", counts) + ".");
            }

            return text.ToString().TrimEnd();
        }, cancellationToken);

    private static string CellText(Cell cell) =>
        string.Join(" ", cell.Blocks.OfType<Para>().Select(p => p.Text)).Trim();

    [McpServerTool(Name = "find_text", ReadOnly = true)]
    [Description("Find text and list the matches with paragraph number, context and an exact location (chars:a-b) usable by other tools. " +
        "mode: text (literal), wildcards (Word wildcards: ? * [a-z] {n} @ < >), regex (.NET regular expression, matched within paragraphs).")]
    public Task<string> FindText(
        [Description("What to find.")] string query,
        [Description("text | wildcards | regex")] string mode = "text",
        [Description("Case-sensitive.")] bool matchCase = false,
        [Description("Whole words only (text mode).")] bool wholeWord = false,
        [Description("Only search inside this location.")] string? location = null,
        [Description("Maximum matches to list.")] int maxResults = 50,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var locator = new Locator(d);
            var scope = location != null ? locator.Resolve(location).Range : d.Content;
            var matches = new List<(int Start, int End, string Text)>();
            if (mode.Equals("regex", StringComparison.OrdinalIgnoreCase))
            {
                var regex = new Regex(query, matchCase ? RegexOptions.None : RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));
                var (first, last) = Wd.ParagraphSpan(d, scope);
                foreach (var para in locator.Model.Paragraphs.Where(p => p.Index >= first && p.Index <= last))
                {
                    foreach (Match m in regex.Matches(para.Text))
                    {
                        if (m.Length == 0)
                        {
                            continue;
                        }

                        // 段落文字和 Word 字符位置一般一一对应；有域代码、隐藏对象时不一致，用 Word 的查找在段内核对
                        var range = Wd.Paragraph(d, para.Index).Range;
                        var candidate = d.Range(range.Start + m.Index, Math.Min(range.Start + m.Index + m.Length, range.End));
                        if (candidate.Text != m.Value)
                        {
                            var found = locator.Find(range, m.Value, matchCase: true, limit: 1);
                            if (found.Count == 0)
                            {
                                continue;
                            }

                            candidate = found[0];
                        }

                        matches.Add((candidate.Start, candidate.End, m.Value));
                        if (matches.Count >= maxResults)
                        {
                            break;
                        }
                    }

                    if (matches.Count >= maxResults)
                    {
                        break;
                    }
                }
            }
            else
            {
                var wildcards = mode.Equals("wildcards", StringComparison.OrdinalIgnoreCase);
                foreach (var r in locator.Find(scope, query, matchCase, wholeWord, wildcards, maxResults + 1))
                {
                    matches.Add((r.Start, r.End, r.Text ?? ""));
                }
            }

            if (matches.Count == 0)
            {
                return $"No matches for \"{query}\".";
            }

            var more = matches.Count > maxResults;
            var results = matches.Take(maxResults).Select(m =>
            {
                var index = Wd.ParagraphIndexAt(d, m.Start);
                var para = locator.Model.Paragraph(index);
                return new
                {
                    paragraph = index,
                    location = $"chars:{m.Start}-{m.End}",
                    match = Wd.Truncate(Wd.CleanText(m.Text), 200),
                    context = para != null ? Context(para.Text, Wd.CleanText(m.Text)) : null,
                };
            }).ToList();
            return Json.Serialize(new { count = results.Count, more = more ? true : (bool?)null, matches = results });
        }, cancellationToken);

    private static string Context(string paragraph, string match)
    {
        var index = paragraph.IndexOf(match, StringComparison.OrdinalIgnoreCase);
        if (index < 0 || paragraph.Length <= 160)
        {
            return Wd.Truncate(paragraph, 160)!;
        }

        var start = Math.Max(0, index - 60);
        var end = Math.Min(paragraph.Length, index + match.Length + 60);
        return (start > 0 ? "…" : "") + paragraph[start..end] + (end < paragraph.Length ? "…" : "");
    }

    [McpServerTool(Name = "get_selection", ReadOnly = true)]
    [Description("What the user has selected (or where the cursor is) in Word: text, paragraph numbers, table cell, page, formatting. Use it when the user says 'this' or 'here'. Also makes that document current.")]
    public Task<string> GetSelection(CancellationToken cancellationToken = default) =>
        word.RunAsync(app =>
        {
            if (app == null)
            {
                return "Word is not running.";
            }

            Word.Selection selection;
            try
            {
                selection = app.Selection;
            }
            catch (COMException)
            {
                return "No Word document window is active.";
            }

            var d = Wd.Try(() => selection.Document);
            if (d == null)
            {
                return "No document is active.";
            }

            word.SetCurrent(d);
            var range = selection.Range;
            var story = range.StoryType;
            var info = new Dictionary<string, object?>
            {
                ["document"] = Wd.Name(d),
                ["type"] = selection.Type.ToString().Replace("wdSelection", "", StringComparison.Ordinal),
                ["location"] = $"chars:{range.Start}-{range.End}",
                ["story"] = story == Word.WdStoryType.wdMainTextStory ? null : story.ToString().Replace("wd", "", StringComparison.Ordinal),
                ["page"] = Wd.Try(() => (int)range.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber]),
            };

            if (story == Word.WdStoryType.wdMainTextStory)
            {
                var (first, last) = Wd.ParagraphSpan(d, range);
                info["paragraphs"] = first == last ? $"p{first}" : $"p{first}-p{last}";
            }

            if (range.Start != range.End)
            {
                info["text"] = Wd.Truncate(Wd.CleanText(range.Text), 2000);
            }

            info["style"] = Wd.Try(() => new StyleResolver(d).Display((Word.Style)range.Paragraphs[1].get_Style()));
            var font = range.Font;
            info["font"] = new
            {
                name = Wd.Try(() => font.Name) is { Length: > 0 } fontName ? fontName : null,
                size = Wd.Try(() => font.Size) is var size and > 0 and < 9999 ? size : (float?)null,
                bold = Wd.Try(() => font.Bold) == -1 ? true : (bool?)null,
                italic = Wd.Try(() => font.Italic) == -1 ? true : (bool?)null,
            };

            if (Wd.Try(() => range.Information[Word.WdInformation.wdWithInTable]) is true)
            {
                var cell = range.Cells[1];
                var tableIndex = 0;
                var tables = d.Tables;
                for (var i = 1; i <= tables.Count; i++)
                {
                    if (range.Start >= tables[i].Range.Start && range.Start <= tables[i].Range.End)
                    {
                        tableIndex = i;
                        break;
                    }
                }

                info["table"] = new { table = tableIndex, row = cell.RowIndex, column = cell.ColumnIndex, location = $"table:{tableIndex}/cell:{cell.RowIndex},{cell.ColumnIndex}" };
            }

            if (selection.InlineShapes.Count > 0)
            {
                info["inlineShapes"] = selection.InlineShapes.Count;
            }

            if (selection.Type == Word.WdSelectionType.wdSelectionShape)
            {
                info["shapes"] = selection.ShapeRange.Cast<Word.Shape>().Select(s => s.Name).ToList();
            }

            return Json.Serialize(info);
        }, cancellationToken, launch: false);
}
