using System.Text.RegularExpressions;
using ModelContextProtocol.Server;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class ContentTools(WordSession word)
{
    [McpServerTool(Name = "insert_content")]
    [Description("Write content (markdown notation below) into the document: headings, paragraphs, lists, tables, equations, images, links, " +
        "footnotes, page/section breaks, table of contents, captions, fields. position: after / before the target, replace it, or start / end " +
        "inside it (for adding text to an existing paragraph). A single plain line placed inside a paragraph joins that paragraph. " +
        "Empty markdown (\"\") inserts one empty paragraph. Returns the new paragraph numbers.\n" + Instructions.Notation)]
    public Task<string> InsertContent(
        [Description(Params.Markdown)] string markdown,
        [Description(Params.Location)] string at = "end",
        [Description("after | before | replace | start | end")] string position = "after",
        [Description("How $…$ equations are written: latex (default) or unicode (UnicodeMath linear format).")] string math = "latex",
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var target = new Locator(d).Resolve(at);
            var result = new ContentInserter(d).Insert(markdown, target, position, math);
            var span = result.First == result.Last ? $"p{result.First}" : $"p{result.First}–p{result.Last}";
            var notes = result.Notes.Count > 0 ? " Note: " + string.Join(" ", result.Notes) : "";
            return $"Inserted {span} ({position} {target.Label}).{notes}{Fonts.NoteForMarkdown(markdown)}";
        }, cancellationToken, undo: "insert content", timeout: TimeSpan.FromSeconds(120));

    [McpServerTool(Name = "delete_content", Destructive = true)]
    [Description("Delete content at a location: paragraphs (p:3-5), a heading section (under:…), a table, an image, a chart, text matches (text:\"…\"#all), a bookmark's text …")]
    public Task<string> DeleteContent(
        [Description(Params.Location)] string location,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var targets = new Locator(d).ResolveAll(location);
            var (kind, _) = (location.Split(':')[0].Trim().ToLowerInvariant(), 0);

            // 从后往前删，前面的位置不受影响
            foreach (var target in targets.OrderByDescending(t => t.Range.Start))
            {
                if (kind == "table" && !location.Contains('/'))
                {
                    target.Range.Tables[1].Delete();
                }
                else if (kind is "image" or "inline" or "picture" or "chart" && target.Range.InlineShapes.Count > 0)
                {
                    target.Range.InlineShapes[1].Delete();
                }
                else
                {
                    target.Range.Delete();
                }
            }

            return targets.Count == 1 ? $"Deleted {targets[0].Label}." : $"Deleted {targets.Count} matches.";
        }, cancellationToken, undo: "delete");

    [McpServerTool(Name = "replace_text", Destructive = true)]
    [Description("Find and replace text, keeping the formatting of the replaced text. mode: text (literal), wildcards (Word wildcards; \\1 refers to groups), " +
        "regex (.NET, $1 refers to groups; matched within paragraphs). Returns how many were replaced.")]
    public Task<string> ReplaceText(
        [Description("Text or pattern to find.")] string find,
        [Description("Replacement text (plain; use format_text afterwards for formatting).")] string replace,
        [Description("text | wildcards | regex")] string mode = "text",
        [Description("Case-sensitive.")] bool matchCase = false,
        [Description("Whole words only (text mode).")] bool wholeWord = false,
        [Description("Replace only the first match instead of all.")] bool firstOnly = false,
        [Description("Only replace inside this location.")] string? location = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var locator = new Locator(d);
            var scope = location != null ? locator.Resolve(location).Range : d.Content;
            var replacements = new List<(Word.Range Range, string Text)>();
            if (mode.Equals("regex", StringComparison.OrdinalIgnoreCase))
            {
                var regex = new Regex(find, matchCase ? RegexOptions.None : RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));
                var (first, last) = Wd.ParagraphSpan(d, scope);
                foreach (var para in locator.Model.Paragraphs.Where(p => p.Index >= first && p.Index <= last))
                {
                    var paragraph = Wd.Paragraph(d, para.Index).Range;
                    foreach (Match m in regex.Matches(para.Text))
                    {
                        if (m.Length == 0)
                        {
                            continue;
                        }

                        var candidate = d.Range(paragraph.Start + m.Index, Math.Min(paragraph.Start + m.Index + m.Length, paragraph.End));
                        if (candidate.Text != m.Value)
                        {
                            var found = locator.Find(paragraph, m.Value, matchCase: true, limit: 1);
                            if (found.Count == 0)
                            {
                                continue;
                            }

                            candidate = found[0];
                        }

                        replacements.Add((candidate, m.Result(replace)));
                    }
                }
            }
            else
            {
                var wildcards = mode.Equals("wildcards", StringComparison.OrdinalIgnoreCase);
                foreach (var range in locator.Find(scope, find, matchCase, wholeWord, wildcards, limit: 10000))
                {
                    replacements.Add((range, wildcards ? WildcardReplacement(range, find, replace, matchCase) : replace));
                }
            }

            if (firstOnly && replacements.Count > 1)
            {
                replacements = replacements.Take(1).ToList();
            }

            // 从后往前替换，前面匹配的位置不受影响；赋 Text 会沿用被替换文字第一个字符的格式
            foreach (var (range, text) in replacements.OrderByDescending(r => r.Range.Start))
            {
                range.Text = text;
            }

            return replacements.Count == 0 ? $"No matches for \"{find}\"; nothing replaced." : $"Replaced {replacements.Count} occurrence(s).";
        }, cancellationToken, undo: "replace text", timeout: TimeSpan.FromSeconds(120));

    /// <summary>通配符替换里的 \1 \2：用 Word 自己对单个匹配做一次替换，结果最准确。</summary>
    private static string WildcardReplacement(Word.Range match, string find, string replace, bool matchCase)
    {
        if (!replace.Contains('\\'))
        {
            return replace;
        }

        var scratch = match.Duplicate;
        var original = scratch.Text;
        var groups = Regex.Matches(replace, @"\\(\d)");
        if (groups.Count == 0)
        {
            return replace;
        }

        // 把 Word 通配符近似换成 .NET 正则，只用来取分组
        var pattern = "^" + WildcardToRegex(find) + "$";
        var m = Regex.Match(original ?? "", pattern, matchCase ? RegexOptions.None : RegexOptions.IgnoreCase);
        return m.Success ? Regex.Replace(replace, @"\\(\d)", g => m.Groups[int.Parse(g.Groups[1].Value)].Value) : replace;
    }

    private static string WildcardToRegex(string wildcard)
    {
        var result = new System.Text.StringBuilder();
        for (var i = 0; i < wildcard.Length; i++)
        {
            var c = wildcard[i];
            switch (c)
            {
                case '?':
                    result.Append('.');
                    break;
                case '*':
                    result.Append(".*?");
                    break;
                case '@':
                    result.Append('+');
                    break;
                case '<':
                    result.Append(@"\b");
                    break;
                case '>':
                    result.Append(@"\b");
                    break;
                case '{':
                    var close = wildcard.IndexOf('}', i);
                    result.Append(wildcard[i..(close + 1)].Replace(';', ','));
                    i = close;
                    break;
                case '[' or ']' or '(' or ')' or '-' or '!':
                    result.Append(c == '!' && i > 0 && wildcard[i - 1] == '[' ? '^' : c);
                    break;
                case '\\':
                    if (i + 1 < wildcard.Length)
                    {
                        result.Append(Regex.Escape(wildcard[++i].ToString()));
                    }

                    break;
                default:
                    result.Append(Regex.Escape(c.ToString()));
                    break;
            }
        }

        return result.ToString();
    }
}
