namespace WordMcp.OpenXml;

/// <summary>读出来的文档：正文的块（段落、表格）按顺序排列，段落编号与 Word 的 Paragraphs 集合一致（从 1 开始）。</summary>
internal sealed class DocModel
{
    public List<Block> Blocks { get; } = [];

    /// <summary>所有段落，包括表格单元格里的；不含表格行尾标记（它们只占编号）。</summary>
    public List<Para> Paragraphs { get; } = [];

    /// <summary>顶层表格，按文档顺序从 1 编号（与 Document.Tables 一致）。</summary>
    public List<TableBlock> Tables { get; } = [];

    /// <summary>嵌入型对象（InlineShapes）、浮动对象、图表、公式的清单，按文档顺序。</summary>
    public List<ObjectInfo> Objects { get; } = [];

    /// <summary>Word 计数的段落总数（含行尾标记）。</summary>
    public int ParagraphCount { get; set; }

    public Para? Paragraph(int index) => Paragraphs.FirstOrDefault(p => p.Index == index);
}

internal abstract class Block;

internal sealed class Para : Block
{
    public int Index { get; init; }
    public string? StyleId { get; init; }
    public string Style { get; init; } = "Normal";

    /// <summary>大纲级别 1–9（标题），正文为 null。</summary>
    public int? Heading { get; init; }

    /// <summary>列表：项目符号为 true、编号为 false、不是列表为 null。</summary>
    public bool? Bullet { get; init; }

    public int ListLevel { get; init; }

    /// <summary>自动编号显示的标签（"1.2"、"第一章"），项目符号和非编号段落为 null。</summary>
    public string? Number { get; init; }

    public string Markdown { get; set; } = "";
    public string Text { get; set; } = "";
    public string? Align { get; init; }

    /// <summary>段落的直接格式（缩进、间距、行距、分页控制），写成 markdown 属性，如 "firstline=2ch line=1.5"。</summary>
    public string? Layout { get; init; }

    /// <summary>这一段的段落标记是分节符时，下一节的起始方式（nextPage、continuous、evenPage、oddPage）。</summary>
    public string? SectionBreak { get; set; }

    /// <summary>所在顶层表格的编号；不在表格里为 0。</summary>
    public int Table { get; init; }

    /// <summary>以这一段开始、在后面某段结束的域（TOC 等），记下代码供标注。</summary>
    public string? FieldStart { get; set; }

    /// <summary>段落有底纹。</summary>
    public bool Shaded { get; init; }

    /// <summary>全部文字是等宽字体且段落有底纹：代码块里的一行。</summary>
    public bool Code { get; set; }

    /// <summary>正好包住整段的书签名（{#name}）。</summary>
    public string? Bookmark { get; init; }

    public bool IsEmpty => Text.Length == 0 && Markdown.Length == 0;
}

internal sealed class TableBlock : Block
{
    public int Number { get; init; }
    public int First { get; set; }
    public int Last { get; set; }
    public string? Style { get; init; }

    /// <summary>表格上直接设的边框，写成 borders 参数的写法（"top:1.5,left:none"）；没设为 null，沿用样式。</summary>
    public string? Borders { get; set; }

    public List<List<Cell>> Rows { get; } = [];
    public int Columns => Rows.Count == 0 ? 0 : Rows.Max(r => r.Sum(c => c.Span));
    public bool Nested { get; init; }
}

internal sealed class Cell
{
    public List<Block> Blocks { get; } = [];
    public int Span { get; init; } = 1;

    /// <summary>纵向合并：restart 是合并区域的首格，continue 是被合并的格子。</summary>
    public string? VMerge { get; init; }
}

/// <summary>文档里的一个对象。Kind：image、chart、smartart、shape、textbox、group、ole、equation。</summary>
internal sealed class ObjectInfo
{
    public string Kind { get; init; } = "";

    /// <summary>InlineShapes 里的序号（嵌入型对象）；浮动对象为 null。</summary>
    public int? Inline { get; init; }

    /// <summary>同类对象里的序号：第几个图表、第几个公式……</summary>
    public int Number { get; init; }

    public string? Name { get; init; }
    public string? Description { get; init; }
    public int Paragraph { get; init; }
    public double? Width { get; init; }
    public double? Height { get; init; }
    public bool Floating { get; init; }
    public string? Detail { get; init; }

    /// <summary>新式图表（瀑布图、树状图……）：Word 的对象模型里看不到它（不在 InlineShapes 里）。</summary>
    public bool Modern { get; init; }
}
