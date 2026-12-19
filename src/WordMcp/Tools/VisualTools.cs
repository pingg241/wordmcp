using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using WordMcp.Rendering;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class VisualTools(WordSession word)
{
    private const int MaxPages = 8;

    [McpServerTool(Name = "render_pages", ReadOnly = true)]
    [Description("Render document pages to PNG images exactly as Word lays them out (via PDF export), so you can see the result: layout, charts, equations, tables. " +
        "At scale 1 one pixel is one point (A4 = 595×842).")]
    public async Task<CallToolResult> RenderPages(
        [Description("Pages: '1', '2-4', or 'p:12' / 'heading:…' / any location to render the page it is on. Up to 8 pages.")] string pages = "1",
        [Description("Pixels per point, 0.5–3. Default 1.")] double scale = 1,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default)
    {
        if (scale is < 0.5 or > 3)
        {
            throw new McpException("scale must be between 0.5 and 3.");
        }

        var (pdf, from, to, total, contents) = await word.RunAsync(document, d =>
        {
            var count = d.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
            int first, last;
            var spec = pages.Trim();
            if (spec.Contains(':') || spec.Equals("selection", StringComparison.OrdinalIgnoreCase) || spec.Equals("end", StringComparison.OrdinalIgnoreCase))
            {
                var range = new Locator(d).Resolve(spec).Range;
                first = (int)range.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber];
                var start = range.Duplicate;
                start.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                var startPage = (int)start.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber];
                (first, last) = (Math.Min(startPage, first), Math.Max(startPage, first));
            }
            else if (spec.Equals("all", StringComparison.OrdinalIgnoreCase))
            {
                (first, last) = (1, count);
            }
            else
            {
                var bits = spec.Split('-', StringSplitOptions.TrimEntries);
                if (!int.TryParse(bits[0], out first) || (bits.Length > 1 && !int.TryParse(bits[1], out last)))
                {
                    throw new McpException($"Invalid pages '{pages}'. Use '1', '2-4' or a location like 'p:12'.");
                }

                last = bits.Length > 1 ? int.Parse(bits[1]) : first;
            }

            first = Math.Clamp(first, 1, Math.Max(count, 1));
            last = Math.Clamp(last, first, Math.Max(count, 1));
            last = Math.Min(last, first + MaxPages - 1);
            return (PageRenderer.Export(d, first, last), first, last, count, Wd.Try(() => PageContents(d, first, last, count)) ?? "");
        }, cancellationToken, timeout: TimeSpan.FromSeconds(120));

        var rendered = await PageRenderer.Render(pdf, from, scale);
        var content = new List<ContentBlock>();
        foreach (var page in rendered)
        {
            content.Add(ImageContentBlock.FromBytes(page.Png, "image/png"));
        }

        content.Add(new TextContentBlock
        {
            Text = $"Page{(from == to ? "" : "s")} {from}{(from == to ? "" : $"–{to}")} of {total}, rendered at {scale} px/pt " +
                $"({rendered.FirstOrDefault()?.Width}×{rendered.FirstOrDefault()?.Height}). {contents}",
        });
        return new CallToolResult { Content = content };
    }

    /// <summary>每页是哪几段；只有空段落的页单独指出（模型常为多出来的空白页用 com_invoke 排查半天）。最后一页没渲染时也看一眼。</summary>
    private static string PageContents(Word.Document d, int first, int last, int total)
    {
        var pages = Enumerable.Range(first, last - first + 1).ToList();
        if (total > last)
        {
            pages.Add(total);
        }

        var parts = new List<string>();
        foreach (var page in pages)
        {
            var start = PageStart(d, page);
            var end = page < total ? PageStart(d, page + 1) : d.Content.End;
            if (end <= start)
            {
                continue;
            }

            var range = d.Range(start, end);
            // 本页最后一个字符（下一页开头的前一个位置）所在的段；页底是空段落时也算上
            var (a, b) = (Wd.ParagraphIndexAt(d, start), Wd.ParagraphIndexAt(d, end - 1));
            var span = a == b ? $"p{a}" : $"p{a}–p{b}";
            var blank = range.Text.Trim('\r', '\n', '\f', '\v', '\a', ' ', '\t', '\u000e', '　').Length == 0 &&
                range.InlineShapes.Count == 0 && range.Tables.Count == 0 && Wd.Try(() => range.ShapeRange.Count) == 0;
            parts.Add(blank
                ? $"page {page}: {span}, only empty paragraphs (delete them or reduce spacing to drop the page)"
                : $"{(page > last ? "last page" : "page")} {page}: {span}");
        }

        return parts.Count == 0 ? "" : char.ToUpperInvariant(parts[0][0]) + string.Join("; ", parts)[1..] + ".";
    }

    private static int PageStart(Word.Document d, int page) =>
        d.GoTo(Word.WdGoToItem.wdGoToPage, Word.WdGoToDirection.wdGoToAbsolute, page).Start;
}
