using System.Text.Json;
using Microsoft.Office.Core;
using ModelContextProtocol.Server;
using WordMcp.Markdown;

namespace WordMcp.Tools;

/// <summary>SmartArt 图形：建在自己的居中段落里（嵌入型），节点按缩进层级生成。</summary>
[McpServerToolType]
public sealed class SmartArtTools(WordSession word)
{
    private const string IdPrefix = "urn:microsoft.com/office/officeart/";

    [McpServerTool(Name = "add_smartart")]
    [Description("Insert a SmartArt diagram (process, cycle, hierarchy/org chart, list, matrix, pyramid, relationship…) as its own centered paragraph. " +
        "Nodes come from text: one per line, two-space indent (or '- ' bullets) for child nodes.")]
    public Task<string> AddSmartArt(
        [Description("Layout id suffix ('default', 'process1', 'cycle2', 'hierarchy1', 'matrix1', 'pyramid1', 'radial1'…), or a name from list_smartart_layouts.")] string layout,
        [Description("Nodes, one per line; indent child nodes by two spaces.")] string text,
        [Description(Params.Location)] string at = "end",
        [Description("after | before | replace")] string position = "after",
        [Description("Width (default: text width).")] JsonElement? width = null,
        [Description("Height (default 55% of the width).")] JsonElement? height = null,
        [Description("Caption below the diagram (numbered, e.g. 图 3).")] string? caption = null,
        [Description("Caption label.")] string captionLabel = "Figure",
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var items = Parse(text);
            var smartLayout = ResolveLayout(d.Application, layout);
            var target = new Locator(d).Resolve(at);
            var textWidth = ContentInserter.TextWidth(target.Range);
            var w = (float)(Units.Points(width) ?? textWidth);
            var h = (float)(Units.Points(height) ?? Math.Round(w * 0.55, 1));

            // 先放一个居中的空段落（可带题注），SmartArt 锚定在它上面再转成嵌入型
            var blocks = new List<MdBlock> { new MdPara(MdParaKind.Normal, 0, [], new MdAttrs([new("align", "center"), new("keepnext", null)], null, inline: false)) };
            if (caption != null)
            {
                blocks.Add(new MdPara(MdParaKind.Caption, 0, MdParser.Inline(caption), MdAttrs.None, captionLabel));
            }

            var result = new ContentInserter(d).Insert(blocks, target, position, "latex", null);
            var anchor = Wd.Paragraph(d, result.First).Range;
            var shape = d.Shapes.AddSmartArt(smartLayout, 0, 0, w, h, anchor);
            SetNodes(shape.SmartArt, items);
            var inline = shape.ConvertToInlineShape();

            // Word 不一定把它锚定在给定的段落（实测会跑到文档开头）：不在那里时复制过去再删掉原来的
            anchor = Wd.Paragraph(d, result.First).Range;
            if (inline.Range.Start < anchor.Start || inline.Range.Start >= anchor.End)
            {
                var point = d.Range(anchor.Start, anchor.Start);
                point.FormattedText = inline.Range.FormattedText;
                var original = inline.Range;
                original.Delete();
                inline = Wd.Paragraph(d, Wd.ParagraphIndexAt(d, point.Start)).Range.InlineShapes[1];
            }

            Wd.Reveal(inline.Range);
            return $"Added SmartArt '{smartLayout.Name}' ({items.Count} nodes, {Wd.Round(w)}×{Wd.Round(h)}pt) at p{result.First}" +
                $"{(result.Last > result.First ? $"–p{result.Last}" : "")}. Restyle or recolor it with com_invoke on InlineShapes(n).SmartArt (Color, QuickStyle).";
        }, cancellationToken, undo: "add SmartArt", timeout: TimeSpan.FromSeconds(120));

    [McpServerTool(Name = "list_smartart_layouts", ReadOnly = true)]
    [Description("List available SmartArt layouts (id suffix and localized name), grouped by category: list, process, cycle, hierarchy, relationship, matrix, pyramid, picture, other.")]
    public Task<string> ListSmartArtLayouts(
        [Description("Only this category.")] string? category = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(app =>
        {
            var groups = Layouts(app!)
                .Select(l => (l.Category, Id: ShortId(l.Id), l.Name))
                .Where(l => category == null || string.Equals(l.Category, category, StringComparison.OrdinalIgnoreCase))
                .GroupBy(l => l.Category)
                .ToDictionary(g => g.Key, g => g.Select(l => $"{l.Id} ({l.Name})").ToList());
            return groups.Count == 0 ? $"No SmartArt layouts in category '{category}'." : Json.Serialize(groups);
        }, cancellationToken);

    /// <summary>每行一个节点；按两个空格（或 "- " 列表的缩进）算层级。</summary>
    private static List<(int Level, string Text)> Parse(string text)
    {
        var items = new List<(int Level, string Text)>();
        foreach (var raw in text.Replace("\r\n", "\n").Split('\n'))
        {
            var expanded = raw.Replace("\t", "  ");
            var trimmed = expanded.TrimStart();
            if (trimmed.Length == 0)
            {
                continue;
            }

            var level = (expanded.Length - trimmed.Length) / 2 + 1;
            if (trimmed.StartsWith("- ", StringComparison.Ordinal) || trimmed.StartsWith("* ", StringComparison.Ordinal))
            {
                trimmed = trimmed[2..];
            }

            items.Add((level, trimmed.Trim()));
        }

        return items.Count > 0 ? items : throw new McpException("SmartArt text needs at least one non-empty line.");
    }

    /// <summary>按层级重建节点树：复用已有的顶层节点（保留版式自带的样式），多余的删除。</summary>
    private static void SetNodes(SmartArt smartArt, List<(int Level, string Text)> items)
    {
        var roots = BuildTree(items);
        var top = smartArt.Nodes;
        var existing = top.Count;
        SmartArtNode? previous = null;
        for (var i = 0; i < roots.Count; i++)
        {
            var node = i < existing ? top[i + 1]
                : previous != null ? previous.AddNode(MsoSmartArtNodePosition.msoSmartArtNodeAfter)
                : top.Add();
            node.TextFrame2.TextRange.Text = roots[i].Text;
            while (node.Nodes.Count > 0)
            {
                node.Nodes[1].Delete();
            }

            AddChildren(node, roots[i].Children);
            previous = node;
        }

        for (var k = top.Count; k > roots.Count; k--)
        {
            top[k].Delete();
        }
    }

    private static void AddChildren(SmartArtNode parent, List<TreeNode> children)
    {
        // 第一个子节点挂到父节点下方，之后的依次接在前一个后面，保证顺序
        SmartArtNode? previous = null;
        foreach (var child in children)
        {
            var node = previous == null
                ? parent.AddNode(MsoSmartArtNodePosition.msoSmartArtNodeBelow)
                : previous.AddNode(MsoSmartArtNodePosition.msoSmartArtNodeAfter);
            node.TextFrame2.TextRange.Text = child.Text;
            AddChildren(node, child.Children);
            previous = node;
        }
    }

    private static List<TreeNode> BuildTree(List<(int Level, string Text)> items)
    {
        var roots = new List<TreeNode>();
        var stack = new List<TreeNode>();
        foreach (var (level, text) in items)
        {
            var node = new TreeNode(text, []);
            // 层级跳跃（如从 1 直接到 3）按"上一级的子节点"处理
            var depth = Math.Min(level - 1, stack.Count);
            stack.RemoveRange(depth, stack.Count - depth);
            (depth == 0 ? roots : stack[^1].Children).Add(node);
            stack.Add(node);
        }

        return roots;
    }

    private static IEnumerable<SmartArtLayout> Layouts(Word.Application app)
    {
        var layouts = app.SmartArtLayouts;
        for (var i = 1; i <= layouts.Count; i++)
        {
            yield return layouts[i];
        }
    }

    /// <summary>布局 id 的末段（如 "process1"）不随界面语言变化，是最稳定的标识。</summary>
    private static string ShortId(string id) => id.StartsWith(IdPrefix, StringComparison.Ordinal) ? id[(id.LastIndexOf('/') + 1)..] : id;

    private static SmartArtLayout ResolveLayout(Word.Application app, string query)
    {
        var layouts = Layouts(app).ToList();
        if (int.TryParse(query, out var index) && index >= 1 && index <= layouts.Count)
        {
            return layouts[index - 1];
        }

        return layouts.FirstOrDefault(l => string.Equals(ShortId(l.Id), query, StringComparison.OrdinalIgnoreCase) || l.Id == query)
            ?? layouts.FirstOrDefault(l => string.Equals(l.Name, query, StringComparison.OrdinalIgnoreCase))
            ?? layouts.FirstOrDefault(l => l.Name.Contains(query, StringComparison.OrdinalIgnoreCase))
            ?? throw new McpException($"SmartArt layout '{query}' not found. Call list_smartart_layouts.");
    }

    private sealed record TreeNode(string Text, List<TreeNode> Children);
}
