using System.Text.RegularExpressions;
using ModelContextProtocol.Server;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed partial class ReferenceTools(WordSession word)
{
    [McpServerTool(Name = "update_fields")]
    [Description("Update every field in the document — tables of contents, caption numbers, cross-references, page numbers in headers/footers — " +
        "and report fields that show errors (e.g. a cross-reference whose target was deleted).")]
    public Task<string> UpdateFields(
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var tocs = 0;
            foreach (Word.TableOfContents toc in d.TablesOfContents)
            {
                toc.Update();
                tocs++;
            }

            var updated = 0;
            var errors = new List<string>();
            foreach (Word.Range story in d.StoryRanges)
            {
                for (var range = story; range != null; range = Wd.Try(() => range.NextStoryRange))
                {
                    var fields = range.Fields;
                    if (fields.Count == 0)
                    {
                        continue;
                    }

                    fields.Update();
                    updated += fields.Count;
                    foreach (Word.Field field in fields)
                    {
                        var result = Wd.Try(() => field.Result.Text) ?? "";
                        if (ErrorPattern().IsMatch(result))
                        {
                            var where = range.StoryType == Word.WdStoryType.wdMainTextStory ? $"p{Wd.ParagraphIndexAt(d, field.Code.Start)}" : range.StoryType.ToString()[2..];
                            errors.Add($"{where}: {{{Wd.CleanText(field.Code.Text).Trim()}}} → \"{Wd.Truncate(Wd.CleanText(result), 80)}\"");
                        }
                    }
                }
            }

            return $"Updated {updated} field(s){(tocs > 0 ? $" and {tocs} table(s) of contents" : "")}." +
                (errors.Count > 0 ? $"\n{errors.Count} field(s) show errors:\n" + string.Join("\n", errors.Take(30)) : "");
        }, cancellationToken, undo: "update fields", timeout: TimeSpan.FromSeconds(120));

    [McpServerTool(Name = "add_caption")]
    [Description("Add a numbered caption (Figure 1, 表 2 …) to an existing table, image or chart, using Word's caption feature so it counts in lists of figures and cross-references. " +
        "Tables are usually captioned above, figures below.")]
    public Task<string> AddCaption(
        [Description("table:N | image:N | chart:N | p:N")] string target,
        [Description("Caption text after the number.")] string text,
        [Description("Label: Figure, Table, Equation, 图, 表 … (created if missing).")] string label = "Figure",
        [Description("above | below (default: above for tables, below otherwise)")] string? position = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var range = new Locator(d).Resolve(target).Range;
            var app = d.Application;
            if (Wd.Try(() => app.CaptionLabels[label]) == null)
            {
                app.CaptionLabels.Add(label);
            }

            var isTable = target.TrimStart().StartsWith("table", StringComparison.OrdinalIgnoreCase);
            var above = position?.Trim().ToLowerInvariant() switch
            {
                "above" or "top" => true,
                "below" or "bottom" => false,
                null => isTable,
                _ => throw new McpException($"Invalid position '{position}'. Use above or below."),
            };
            if (isTable && range.Tables.Count > 0)
            {
                range = range.Tables[1].Range;
            }

            // 中文标签（图、表）后面不加空格的冒号习惯各异：标题文字前统一留一个空格，和 Word 对话框插入的一样
            range.InsertCaption(label, " " + text.Trim(), Position: above ? Word.WdCaptionPosition.wdCaptionPositionAbove : Word.WdCaptionPosition.wdCaptionPositionBelow);
            // 插入后原来的范围可能把题注也包了进去：重新定位目标再找它前后的段落
            var moved = new Locator(d).Resolve(target).Range;
            if (isTable && moved.Tables.Count > 0)
            {
                moved = moved.Tables[1].Range;
            }

            var caption = FindCaption(d, moved, above);
            if (caption != null)
            {
                caption.ParagraphFormat.Alignment = isTable && above ? caption.ParagraphFormat.Alignment : Word.WdParagraphAlignment.wdAlignParagraphCenter;
            }

            return caption == null ? "Added the caption." : $"Added caption \"{Wd.CleanText(caption.Text).Trim()}\" at p{Wd.ParagraphIndexAt(d, caption.Start)}.";
        }, cancellationToken, undo: "add caption");

    [McpServerTool(Name = "insert_cross_reference")]
    [Description("Insert a live cross-reference that updates when things move: to a caption (\"Figure 2\", \"表 1\"), a heading (heading:<text>), a bookmark, or a footnote. " +
        "kind: label (\"图 2\"), caption (the whole caption), text (caption text or heading text), page (page number), number (heading number), above (\"above\"/\"below\").")]
    public Task<string> InsertCrossReference(
        [Description("Where to insert: " + Params.Location + " (inserted at its end; use text:\"…\" to place it after specific words).")] string at,
        [Description("Target: a caption like \"Figure 2\" / \"图 2\" / \"表 1\", heading:<text>, bookmark:<name>, footnote:N.")] string to,
        [Description("label | caption | text | page | number | above")] string kind = "label",
        [Description("Make it a clickable link.")] bool link = true,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var point = new Locator(d).Resolve(at).Range;
            point = point.Duplicate;
            if (point.Text is { Length: > 0 } t && t.EndsWith('\r'))
            {
                point.SetRange(point.End - 1, point.End - 1);
            }
            else
            {
                point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            }

            object type;
            object item;
            Word.WdReferenceKind referenceKind;
            var spec = to.Trim();
            if (spec.StartsWith("heading:", StringComparison.OrdinalIgnoreCase))
            {
                type = Word.WdReferenceType.wdRefTypeHeading;
                item = FindItem(d, type, spec[8..].Trim(), "heading");
                referenceKind = Kind(kind, Word.WdReferenceKind.wdContentText);
            }
            else if (spec.StartsWith("bookmark:", StringComparison.OrdinalIgnoreCase))
            {
                type = Word.WdReferenceType.wdRefTypeBookmark;
                item = spec[9..].Trim();
                referenceKind = Kind(kind, Word.WdReferenceKind.wdContentText);
            }
            else if (spec.StartsWith("footnote:", StringComparison.OrdinalIgnoreCase))
            {
                type = Word.WdReferenceType.wdRefTypeFootnote;
                item = spec[9..].Trim();
                referenceKind = Word.WdReferenceKind.wdFootnoteNumber;
            }
            else if (CaptionPattern().Match(spec) is { Success: true } caption)
            {
                // 题注：类型就是标签名，条目是该标签的第 N 个题注
                var label = caption.Groups["label"].Value.Trim();
                type = label;
                var items = d.GetCrossReferenceItems(label) as Array;
                var number = int.Parse(caption.Groups["number"].Value);
                if (items == null || number < 1 || number > items.Length)
                {
                    throw new McpException($"There is no caption \"{label} {number}\" (the document has {items?.Length ?? 0} {label} caption(s)).");
                }

                item = number.ToString();
                referenceKind = Kind(kind, Word.WdReferenceKind.wdOnlyLabelAndNumber);
            }
            else
            {
                throw new McpException("Invalid target. Use \"Figure 2\" / \"图 2\" / \"表 1\", heading:<text>, bookmark:<name> or footnote:N.");
            }

            var start = point.Start;
            point.InsertCrossReference(type, referenceKind, item, link);
            var inserted = d.Range(start, Math.Max(start, point.End));
            var field = d.Range(start, start + 1).Fields.Count > 0 ? d.Range(start, start + 1).Fields[1] : null;
            var shown = field != null ? Wd.CleanText(field.Result.Text) : Wd.CleanText(inserted.Text);
            return $"Inserted a cross-reference to {to} showing \"{shown}\" at p{Wd.ParagraphIndexAt(d, start)}.";
        }, cancellationToken, undo: "cross-reference");

    [McpServerTool(Name = "manage_bookmarks")]
    [Description("List, add or delete bookmarks. Bookmarks mark places for links ([text](#name)), cross-references ([[ref name]]) and the bookmark:<name> location.")]
    public Task<string> ManageBookmarks(
        [Description("list | add | delete")] string action = "list",
        [Description("Bookmark name (letters, digits, underscores; must start with a letter).")] string? name = null,
        [Description("add: what the bookmark covers. " + Params.Location)] string? location = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            switch (action.Trim().ToLowerInvariant())
            {
                case "add":
                    if (name == null || !BookmarkName().IsMatch(name))
                    {
                        throw new McpException("Bookmark names start with a letter and contain only letters, digits and underscores (max 40).");
                    }

                    var range = new Locator(d).Resolve(location ?? "selection").Range;
                    d.Bookmarks.Add(name, range);
                    return $"Added bookmark '{name}' on \"{Wd.Truncate(Wd.CleanText(range.Text), 80)}\" (p{Wd.ParagraphIndexAt(d, range.Start)}).";
                case "delete":
                    if (name == null || !d.Bookmarks.Exists(name))
                    {
                        throw new McpException($"Bookmark '{name}' does not exist.");
                    }

                    d.Bookmarks[name].Delete();
                    return $"Deleted bookmark '{name}'.";
                default:
                    var list = new List<object>();
                    d.Bookmarks.ShowHidden = false;
                    foreach (Word.Bookmark b in d.Bookmarks)
                    {
                        list.Add(new { name = b.Name, paragraph = Wd.ParagraphIndexAt(d, b.Range.Start), text = Wd.Truncate(Wd.CleanText(b.Range.Text), 80) });
                    }

                    return Json.Serialize(new { count = list.Count, bookmarks = list });
            }
        }, cancellationToken, undo: "bookmark");

    private static Word.WdReferenceKind Kind(string kind, Word.WdReferenceKind fallback) => kind.Trim().ToLowerInvariant() switch
    {
        "label" => Word.WdReferenceKind.wdOnlyLabelAndNumber,
        "caption" => Word.WdReferenceKind.wdEntireCaption,
        "text" => fallback == Word.WdReferenceKind.wdOnlyLabelAndNumber ? Word.WdReferenceKind.wdOnlyCaptionText : Word.WdReferenceKind.wdContentText,
        "page" => Word.WdReferenceKind.wdPageNumber,
        "number" => Word.WdReferenceKind.wdNumberNoContext,
        "fullnumber" => Word.WdReferenceKind.wdNumberFullContext,
        "above" or "position" => Word.WdReferenceKind.wdPosition,
        _ => fallback,
    };

    // 标题和编号项：GetCrossReferenceItems 返回的条目文字里找（去掉前导空白和编号）
    private static string FindItem(Word.Document d, object type, string text, string what)
    {
        var items = d.GetCrossReferenceItems(type) as Array ?? Array.Empty<string>();
        var list = items.Cast<object>().Select(o => o?.ToString()?.Trim() ?? "").ToList();
        var index = list.FindIndex(s => s.Equals(text, StringComparison.OrdinalIgnoreCase));
        if (index < 0)
        {
            index = list.FindIndex(s => s.EndsWith(text, StringComparison.OrdinalIgnoreCase) || s.Contains(text, StringComparison.OrdinalIgnoreCase));
        }

        return index >= 0 ? (index + 1).ToString() : throw new McpException($"No {what} matches \"{text}\".");
    }

    private static Word.Range? FindCaption(Word.Document d, Word.Range target, bool above)
    {
        var paragraph = above
            ? d.Range(target.Start, target.Start).Paragraphs[1].Previous()
            : d.Range(Math.Max(target.Start, target.End - 1), Math.Max(target.Start, target.End - 1)).Paragraphs[1].Next();
        return paragraph?.Range;
    }

    [GeneratedRegex(@"(错误|Error)[!！]", RegexOptions.IgnoreCase)]
    private static partial Regex ErrorPattern();

    [GeneratedRegex(@"^(?<label>\D+?)\s*(?<number>\d+)$")]
    private static partial Regex CaptionPattern();

    [GeneratedRegex(@"^[A-Za-z\p{L}][\w]{0,39}$")]
    private static partial Regex BookmarkName();
}
