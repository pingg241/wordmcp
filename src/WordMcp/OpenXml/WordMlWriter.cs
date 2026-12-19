using System.Globalization;
using System.Xml.Linq;
using WordMcp.Markdown;

namespace WordMcp.OpenXml;

/// <summary>写入时要用到的样式：名字 → 目标文档里的样式 id（由 StyleResolver 事先确保都已实例化）。</summary>
internal sealed class StyleIds
{
    private readonly Dictionary<(string Name, string Type), string> _ids = [];

    public void Add(string name, string type, string id) => _ids[(name.ToLowerInvariant(), type)] = id;

    public string? Get(string name, string type) => _ids.GetValueOrDefault((name.ToLowerInvariant(), type));
}

/// <summary>插入后要由 COM 补做的位置：用隐藏书签标出（分节符、目录、Word 才能处理的图片格式、脚注）。</summary>
internal sealed record Placeholder(string Bookmark, string Kind, string Argument, List<MdInline>? Content = null, MdAttrs? Attrs = null);

/// <summary>
/// 块列表 → 可交给 Range.InsertXML 的 Flat OPC 包。
/// 样式部件用目标文档自己的 styles.xml，样式 id 因此完全对得上；列表各自生成编号定义，Word 插入时会重新编号避免冲突。
/// </summary>
internal sealed class WordMlWriter
{
    private static readonly XNamespace W = Ns.W;
    private const int Twips = 20;
    private const long Emu = 12700;

    private static readonly HashSet<string> CjkFonts = new(StringComparer.OrdinalIgnoreCase)
    {
        "SimSun", "SimHei", "Microsoft YaHei", "Microsoft JhengHei", "KaiTi", "FangSong", "DengXian", "NSimSun", "PMingLiU", "MingLiU",
        "Noto Sans CJK SC", "Noto Serif CJK SC", "Source Han Sans SC", "Source Han Serif SC", "MS Mincho", "MS Gothic", "Yu Gothic", "Yu Mincho",
        "Malgun Gothic", "STSong", "STHeiti", "STKaiti", "STFangsong", "HarmonyOS Sans SC",
    };

    private static readonly Dictionary<string, string> NamedColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["black"] = "000000", ["white"] = "FFFFFF", ["red"] = "FF0000", ["darkred"] = "C00000", ["green"] = "00B050", ["darkgreen"] = "006400",
        ["blue"] = "0070C0", ["darkblue"] = "002060", ["navy"] = "000080", ["yellow"] = "FFFF00", ["orange"] = "FFC000", ["purple"] = "7030A0",
        ["gray"] = "808080", ["grey"] = "808080", ["lightgray"] = "D9D9D9", ["darkgray"] = "404040", ["teal"] = "008080", ["brown"] = "843C0C",
    };

    // Office 默认主题的颜色，写 themeColor 时 w:val 需要一个值
    private static readonly Dictionary<string, string> ThemeColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["accent1"] = "4472C4", ["accent2"] = "ED7D31", ["accent3"] = "A5A5A5", ["accent4"] = "FFC000", ["accent5"] = "5B9BD5", ["accent6"] = "70AD47",
        ["text1"] = "000000", ["text2"] = "44546A", ["background1"] = "FFFFFF", ["background2"] = "E7E6E6", ["dark1"] = "000000", ["light1"] = "FFFFFF",
        ["dark2"] = "44546A", ["light2"] = "E7E6E6", ["hyperlink"] = "0563C1",
    };

    private static readonly Dictionary<string, string> Highlights = new(StringComparer.OrdinalIgnoreCase)
    {
        ["yellow"] = "yellow", ["green"] = "green", ["brightgreen"] = "green", ["cyan"] = "cyan", ["turquoise"] = "cyan", ["magenta"] = "magenta",
        ["pink"] = "magenta", ["blue"] = "blue", ["red"] = "red", ["darkblue"] = "darkBlue", ["darkcyan"] = "darkCyan", ["teal"] = "darkCyan",
        ["darkgreen"] = "darkGreen", ["darkmagenta"] = "darkMagenta", ["violet"] = "darkMagenta", ["darkred"] = "darkRed",
        ["darkyellow"] = "darkYellow", ["gray"] = "lightGray", ["lightgray"] = "lightGray", ["gray25"] = "lightGray", ["darkgray"] = "darkGray",
        ["gray50"] = "darkGray", ["black"] = "black", ["white"] = "white",
    };

    private readonly StyleIds _styles;
    private readonly double _textWidth;
    private readonly string? _baseDirectory;
    private readonly List<XElement> _rels = [];
    private readonly List<(string Name, string ContentType, byte[] Data)> _media = [];
    private readonly List<MdChart> _charts = [];
    private readonly List<XElement> _abstractNums = [];
    private readonly List<XElement> _nums = [];
    private readonly string _tag = Guid.NewGuid().ToString("N")[..8];
    private int _relId;
    private int _bookmarkId = 9000;
    private int _drawingId = 9000;
    private int _listId;

    public List<Placeholder> Placeholders { get; } = [];
    public List<string> Notes { get; } = [];

    public WordMlWriter(StyleIds styles, double textWidth, string? baseDirectory)
    {
        _styles = styles;
        _textWidth = textWidth;
        _baseDirectory = baseDirectory;
    }

    /// <summary>这些块用到的样式（名字, 类型），供事先在目标文档里实例化。</summary>
    public static HashSet<(string Name, string Type)> RequiredStyles(IEnumerable<MdBlock> blocks)
    {
        var styles = new HashSet<(string, string)>();
        foreach (var block in blocks)
        {
            if (block.Attrs["style"] is { } explicitStyle)
            {
                styles.Add((explicitStyle, block is MdTable ? "table" : "paragraph"));
            }

            switch (block)
            {
                case MdPara para:
                    switch (para.Kind)
                    {
                        case MdParaKind.Heading:
                            styles.Add(($"heading {para.Level}", "paragraph"));
                            break;
                        case MdParaKind.Bullet or MdParaKind.Numbered or MdParaKind.ListContinue:
                            styles.Add(("List Paragraph", "paragraph"));
                            break;
                        case MdParaKind.Quote:
                            styles.Add(("Quote", "paragraph"));
                            break;
                        case MdParaKind.Caption:
                            styles.Add(("caption", "paragraph"));
                            break;
                    }

                    AddInlineStyles(para.Content, styles);
                    break;
                case MdTable table:
                    if (table.Attrs["style"] == null)
                    {
                        styles.Add(("Table Grid", "table"));
                    }

                    foreach (var cell in table.Rows.SelectMany(r => r))
                    {
                        foreach (var paragraph in cell.Paragraphs)
                        {
                            AddInlineStyles(paragraph, styles);
                        }
                    }

                    break;
            }
        }

        return styles;
    }

    private static void AddInlineStyles(IEnumerable<MdInline> inlines, HashSet<(string, string)> styles)
    {
        foreach (var inline in inlines)
        {
            switch (inline)
            {
                case MdLink link:
                    styles.Add(("Hyperlink", "character"));
                    AddInlineStyles(link.Content, styles);
                    break;
                case MdText { Style.CharStyle: { } charStyle }:
                    styles.Add((charStyle, "character"));
                    break;
                case MdBookmark { Content: { } content }:
                    AddInlineStyles(content, styles);
                    break;
            }
        }
    }

    public FlatOpc Build(List<MdBlock> blocks, XDocument? stylesPart)
    {
        var body = new XElement(W + "body");
        var lists = PlanLists(blocks);
        for (var i = 0; i < blocks.Count; i++)
        {
            // 紧挨着的两个表格 Word 会并成一个，中间垫一个空段落
            if (i > 0 && blocks[i] is MdTable && blocks[i - 1] is MdTable)
            {
                body.Add(new XElement(W + "p"));
            }

            foreach (var element in Block(blocks[i], lists.GetValueOrDefault(i)))
            {
                body.Add(element);
            }
        }

        var package = new FlatOpc();
        package.AddXml("/_rels/.rels", "application/vnd.openxmlformats-package.relationships+xml", Relationships(
            [Rel("rId1", Ns.OfficeDocumentRel, "word/document.xml")]));

        var document = new XDocument(new XElement(W + "document",
            new XAttribute(XNamespace.Xmlns + "w", W.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "m", Ns.M.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "wp", Ns.Wp.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "pic", Ns.Pic.NamespaceName),
            body));
        package.AddXml(FlatOpc.DocumentPart, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", document);

        if (stylesPart != null)
        {
            // 样式表取自目标文档，样式本来就在那里。去掉样式上的编号（标题编号的 numPr）：包里没有对应的 numbering 定义，
            // 留着的话 Word 会按默认缩进新建一套列表，插进来的标题平白缩进（实测二级标题左缩进 72pt）
            var styles = new XDocument(stylesPart);
            styles.Descendants(W + "style").Elements(W + "pPr").Elements(W + "numPr").Remove();
            _rels.Add(Rel("rIdStyles", Ns.StylesRel, "styles.xml"));
            package.AddXml("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", styles);
        }

        if (_nums.Count > 0)
        {
            _rels.Add(Rel("rIdNumbering", Ns.NumberingRel, "numbering.xml"));
            package.AddXml("/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
                new XDocument(new XElement(W + "numbering", new XAttribute(XNamespace.Xmlns + "w", W.NamespaceName), _abstractNums, _nums)));
        }

        foreach (var (name, contentType, data) in _media)
        {
            package.AddBinary($"/word/media/{name}", contentType, data);
        }

        for (var i = 0; i < _charts.Count; i++)
        {
            var chart = _charts[i];
            var n = $"{_tag}{i + 1}";
            var part = chart.Modern ? $"/word/charts/chartEx{n}.xml" : $"/word/charts/chart{n}.xml";
            package.AddXml(part, chart.Modern ? "application/vnd.ms-office.chartex+xml" : "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", chart.Chart);
            package.AddXml($"/word/charts/style{n}.xml", "application/vnd.ms-office.chartstyle+xml", Charts.Opc.Load(new MemoryStream(chart.Style)));
            package.AddXml($"/word/charts/colors{n}.xml", "application/vnd.ms-office.chartcolorstyle+xml", Charts.Opc.Load(new MemoryStream(chart.Colors)));
            package.AddXml(FlatOpc.RelsName(part), "application/vnd.openxmlformats-package.relationships+xml", Relationships(
                [Rel("rId1", Ns.ChartStyleRel, $"style{n}.xml"), Rel("rId2", Ns.ChartColorsRel, $"colors{n}.xml")]));
        }

        package.AddXml("/word/_rels/document.xml.rels", "application/vnd.openxmlformats-package.relationships+xml", Relationships(_rels));
        return package;
    }

    private static XDocument Relationships(IEnumerable<XElement> rels) =>
        new(new XElement(Ns.Rel + "Relationships", rels));

    private static XElement Rel(string id, string type, string target, bool external = false)
    {
        var rel = new XElement(Ns.Rel + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", target));
        if (external)
        {
            rel.Add(new XAttribute("TargetMode", "External"));
        }

        return rel;
    }

    // ---------------- 块 ----------------

    private IEnumerable<XElement> Block(MdBlock block, ListPlan? list) => block switch
    {
        MdPara para => [Paragraph(para, list)],
        MdCode code => Code(code),
        MdTable table => Table(table),
        MdMath math => [DisplayMath(math)],
        MdRule rule => [new XElement(W + "p", new XElement(W + "pPr",
            new XElement(W + "pBdr", new XElement(W + "bottom", Attr("val", "single"), Attr("sz", "6"), Attr("space", "1"), Attr("color", "auto")))))],
        MdDirective directive => Directive(directive),
        _ => [],
    };

    private XElement Paragraph(MdPara para, ListPlan? list)
    {
        var pPr = new XElement(W + "pPr");
        var styleName = para.Attrs["style"] ?? para.Kind switch
        {
            MdParaKind.Heading => $"heading {para.Level}",
            MdParaKind.Bullet or MdParaKind.Numbered or MdParaKind.ListContinue => "List Paragraph",
            MdParaKind.Quote => "Quote",
            MdParaKind.Caption => "caption",
            _ => null,
        };

        var runStyle = MdStyle.Plain.With(RunAttrs(para.Attrs));
        var content = para.Content;
        var onlyImage = content.Count == 1 && content[0] is MdImage or MdChart;

        // 单独一行的图片和题注默认居中（中文排版的通行做法）
        var props = ParagraphProps(para.Attrs, list, onlyImage || para.Kind == MdParaKind.Caption ? "center" : null);
        var p = new XElement(W + "p", pPr);
        if (styleName != null && _styles.Get(styleName, "paragraph") is { } styleId)
        {
            pPr.Add(new XElement(W + "pStyle", Attr("val", styleId)));
        }

        foreach (var prop in props)
        {
            pPr.Add(prop);
        }

        if (!pPr.HasElements)
        {
            pPr.Remove();
        }

        if (para.Attrs.Id is { } id)
        {
            content = [new MdBookmark(id, content)];
        }

        if (para.Kind == MdParaKind.Caption && para.CaptionLabel is { } label)
        {
            // 题注：标签 + SEQ 编号域 + 正文，与 Word"插入题注"生成的一样
            var text = content.FirstOrDefault() is MdText first && first.Text.Length > 0 && char.IsPunctuation(first.Text[0]) ? "" : " ";
            content =
            [
                new MdText(label + " ", MdStyle.Plain),
                new MdField($"SEQ {label} \\* ARABIC", MdStyle.Plain),
                new MdText(text, MdStyle.Plain),
                .. content,
            ];
        }

        foreach (var element in Inlines(content, runStyle, p))
        {
            p.Add(element);
        }

        return p;
    }

    /// <summary>行尾属性里属于文字格式的部分：作用到整段的每段文字。</summary>
    private static MdAttrs RunAttrs(MdAttrs attrs)
    {
        var runKeys = new HashSet<string> { "b", "bold", "i", "italic", "u", "underline", "s", "strike", "dstrike", "color", "highlight",
            "size", "font", "eafont", "caps", "smallcaps", "hidden", "spacing" };
        return new MdAttrs(attrs.Values.Where(v => runKeys.Contains(v.Key)).ToList(), null, inline: false);
    }

    private List<XElement> ParagraphProps(MdAttrs attrs, ListPlan? list, string? defaultAlign)
    {
        // 顺序按 CT_PPr 的 schema：keepNext, keepLines, pageBreakBefore, numPr, pBdr, shd, tabs, spacing, ind, contextualSpacing, jc, outlineLvl
        var props = new List<XElement>();
        if (attrs.Has("keep") || attrs.Has("keepnext"))
        {
            props.Add(new XElement(W + "keepNext"));
        }

        if (attrs.Has("keeplines"))
        {
            props.Add(new XElement(W + "keepLines"));
        }

        if (attrs.Has("pagebreak"))
        {
            props.Add(new XElement(W + "pageBreakBefore"));
        }

        if (list is { NumId: > 0 } && !list.Continue)
        {
            props.Add(new XElement(W + "numPr",
                new XElement(W + "ilvl", Attr("val", list.Level.ToString(CultureInfo.InvariantCulture))),
                new XElement(W + "numId", Attr("val", list.NumId.ToString(CultureInfo.InvariantCulture)))));
        }

        if ((attrs["borders"] ?? attrs["border"]) is { } border)
        {
            props.Add(Borders(W + "pBdr", border));
        }

        if ((attrs["bg"] ?? attrs["fill"] ?? attrs["shading"]) is { } fill)
        {
            props.Add(Shading(fill));
        }

        if (attrs["tabs"] is { } tabs && TabSpec.Xml(tabs, _textWidth) is { } tabStops)
        {
            props.Add(tabStops);
        }

        var spacing = new XElement(W + "spacing");
        if (attrs["before"] is { } before)
        {
            spacing.Add(Attr("before", TwipsOf(before)));
        }

        if (attrs["after"] is { } after)
        {
            spacing.Add(Attr("after", TwipsOf(after)));
        }

        if (attrs["line"] is { } line)
        {
            if (double.TryParse(line, NumberStyles.Float, CultureInfo.InvariantCulture, out var multiple))
            {
                spacing.Add(Attr("line", ((int)Math.Round(multiple * 240)).ToString(CultureInfo.InvariantCulture)), Attr("lineRule", "auto"));
            }
            else
            {
                var atLeast = line.StartsWith(">=", StringComparison.Ordinal) || line.StartsWith("atleast", StringComparison.OrdinalIgnoreCase);
                var value = atLeast ? line.TrimStart('>', '=').Replace("atleast", "", StringComparison.OrdinalIgnoreCase).Trim() : line;
                spacing.Add(Attr("line", TwipsOf(value)), Attr("lineRule", atLeast ? "atLeast" : "exact"));
            }
        }

        if (spacing.HasAttributes)
        {
            props.Add(spacing);
        }

        var ind = new XElement(W + "ind");
        if (list != null)
        {
            // 中文模板的"列出段落"样式自带首行缩进 2 字符，按字符的缩进优先于按长度的，要显式清掉
            ind.Add(Attr("left", list.Indent.ToString(CultureInfo.InvariantCulture)), Attr("firstLineChars", "0"));
            if (!list.Continue)
            {
                ind.Add(Attr("hanging", ListPlan.Hanging.ToString(CultureInfo.InvariantCulture)));
            }
        }

        Indent(ind, "left", attrs["indent"] ?? attrs["left"]);
        Indent(ind, "right", attrs["right"]);
        Indent(ind, "firstLine", attrs["firstline"] ?? attrs["first"]);
        Indent(ind, "hanging", attrs["hanging"]);
        if (ind.HasAttributes)
        {
            props.Add(ind);
        }

        // 列表项的"列出段落"样式不在同样式段落之间加段前段后距；明确给了 before/after（如题目后留答题空白）就要生效
        if (list != null && (attrs["before"] != null || attrs["after"] != null))
        {
            props.Add(new XElement(W + "contextualSpacing", Attr("val", "0")));
        }

        if ((attrs["align"] ?? defaultAlign) is { } align)
        {
            props.Add(new XElement(W + "jc", Attr("val", Justification(align))));
        }

        if ((attrs["outline"] ?? attrs["outlinelevel"]) is { } outline)
        {
            var level = outline.Equals("body", StringComparison.OrdinalIgnoreCase) ? 9 : int.Parse(outline, CultureInfo.InvariantCulture) - 1;
            props.Add(new XElement(W + "outlineLvl", Attr("val", Math.Clamp(level, 0, 9).ToString(CultureInfo.InvariantCulture))));
        }

        return props;
    }

    /// <summary>缩进：带 ch 单位时写成字符数（首行缩进 2 字符这类中文排版习惯），否则换算成 twip。</summary>
    private static void Indent(XElement ind, string side, string? value)
    {
        if (value == null)
        {
            return;
        }

        if (side == "firstLine")
        {
            ind.Attribute(W + "hanging")?.Remove();
        }

        if (side == "hanging")
        {
            ind.Attribute(W + "firstLine")?.Remove();
        }

        var text = value.Trim().ToLowerInvariant();
        if (text.EndsWith("ch", StringComparison.Ordinal) &&
            double.TryParse(text[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var chars))
        {
            ind.SetAttributeValue(W + (side + "Chars"), ((int)Math.Round(chars * 100)).ToString(CultureInfo.InvariantCulture));
            return;
        }

        // 按长度给出时同时写 xxxChars="0"：按字符的缩进优先，不写的话会继承样式里的"首行缩进 2 字符"
        ind.SetAttributeValue(W + side, TwipsOf(value));
        ind.SetAttributeValue(W + (side + "Chars"), "0");
    }

    private static string Justification(string align) => align.ToLowerInvariant() switch
    {
        "center" or "centre" or "middle" => "center",
        "right" or "end" => "right",
        "justify" or "both" => "both",
        "distribute" => "distribute",
        _ => "left",
    };

    private static string TwipsOf(string value) =>
        ((int)Math.Round(MdAttrs.Points(value) * Twips)).ToString(CultureInfo.InvariantCulture);

    /// <summary>段落边框（pBdr），写法同 <see cref="BorderSpec"/>；border=true / box 是四周框线，insideH 是相邻段落之间的线。</summary>
    private static XElement Borders(XName name, string spec)
    {
        var sides = BorderSpec.Parse(spec.Trim().ToLowerInvariant() is "true" or "1" or "box" ? "outside" : spec).Sides;
        var borders = new XElement(name);
        foreach (var (side, element) in new[] { ("top", "top"), ("left", "left"), ("bottom", "bottom"), ("right", "right"), ("insideH", "between") })
        {
            if (sides.TryGetValue(side, out var line))
            {
                var xml = BorderSpec.Xml(W + element, line);
                if (line.On)
                {
                    xml.SetAttributeValue(W + "space", side is "left" or "right" ? "4" : "1");
                }

                borders.Add(xml);
            }
        }

        return borders;
    }

    private static XElement Shading(string fill) =>
        new(W + "shd", Attr("val", "clear"), Attr("color", "auto"), Attr("fill", Hex(fill) ?? "auto"));

    private IEnumerable<XElement> Code(MdCode code)
    {
        var lines = code.Lines.Count == 0 ? [""] : code.Lines;
        for (var i = 0; i < lines.Count; i++)
        {
            var spacing = new XElement(W + "spacing", Attr("before", i == 0 ? "120" : "0"), Attr("after", i == lines.Count - 1 ? "120" : "0"),
                Attr("line", "240"), Attr("lineRule", "auto"));
            var pPr = new XElement(W + "pPr");
            if (i < lines.Count - 1)
            {
                pPr.Add(new XElement(W + "keepNext"));
            }

            pPr.Add(new XElement(W + "keepLines"), Shading("F2F2F2"), spacing, new XElement(W + "ind", Attr("left", "113"), Attr("right", "113")),
                new XElement(W + "jc", Attr("val", "left")));
            var p = new XElement(W + "p", pPr);
            if (lines[i].Length > 0)
            {
                var rPr = new XElement(W + "rPr",
                    new XElement(W + "rFonts", Attr("ascii", "Consolas"), Attr("hAnsi", "Consolas"), Attr("cs", "Consolas")),
                    new XElement(W + "noProof"),
                    new XElement(W + "sz", Attr("val", "19")), new XElement(W + "szCs", Attr("val", "19")));
                foreach (var element in TextRuns(lines[i], rPr))
                {
                    p.Add(element);
                }
            }

            yield return p;
        }
    }

    private XElement DisplayMath(MdMath math)
    {
        var pPr = new XElement(W + "pPr", ParagraphProps(math.Attrs, null, "center"));

        // 编号要等 Word 把公式 BuildUp 之后才能加（包进公式数组），先用书签记下位置
        XElement[] mark = [];
        if (math.Number != null)
        {
            var name = NewPlaceholder("eqnumber", math.Number);
            mark =
            [
                new XElement(W + "bookmarkStart", Attr("id", (++_bookmarkId).ToString(CultureInfo.InvariantCulture)), Attr("name", name)),
                new XElement(W + "bookmarkEnd", Attr("id", _bookmarkId.ToString(CultureInfo.InvariantCulture))),
            ];
        }

        return new XElement(W + "p", pPr.HasElements ? pPr : null, mark,
            new XElement(Ns.M + "oMathPara", new XElement(Ns.M + "oMath", MathRun(math.Latex))));
    }

    private static XElement MathRun(string latex) =>
        new(Ns.M + "r", new XElement(Ns.M + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), latex));

    private IEnumerable<XElement> Directive(MdDirective directive)
    {
        switch (directive.Name)
        {
            case "pagebreak":
                yield return new XElement(W + "p", new XElement(W + "r", new XElement(W + "br", Attr("type", "page"))));
                break;
            case "columnbreak":
                yield return new XElement(W + "p", new XElement(W + "r", new XElement(W + "br", Attr("type", "column"))));
                break;
            case "section" or "sectionbreak":
                yield return PlaceholderParagraph("section", directive.Args.Length > 0 ? directive.Args : "nextPage");
                break;
            case "toc":
                yield return PlaceholderParagraph("toc", directive.Args.Length > 0 ? directive.Args : "1-3");
                break;
        }
    }

    private XElement PlaceholderParagraph(string kind, string argument)
    {
        var name = NewPlaceholder(kind, argument);
        return new XElement(W + "p",
            new XElement(W + "bookmarkStart", Attr("id", (++_bookmarkId).ToString(CultureInfo.InvariantCulture)), Attr("name", name)),
            new XElement(W + "bookmarkEnd", Attr("id", _bookmarkId.ToString(CultureInfo.InvariantCulture))));
    }

    private string NewPlaceholder(string kind, string argument, List<MdInline>? content = null, MdAttrs? attrs = null)
    {
        var name = $"_Wm{_tag}{Placeholders.Count}";
        Placeholders.Add(new Placeholder(name, kind, argument, content, attrs));
        return name;
    }

    // ---------------- 表格 ----------------

    private IEnumerable<XElement> Table(MdTable table)
    {
        var columns = Math.Max(1, table.Rows.Max(r => r.Count));
        var styleName = table.Attrs["style"] ?? "Table Grid";
        var styleId = _styles.Get(styleName, "table");
        var plainGrid = styleName.Equals("Table Grid", StringComparison.OrdinalIgnoreCase);
        var headerRows = int.TryParse(table.Attrs["header"], out var h) ? Math.Max(0, h) : 1;

        // 表格宽度：默认占满版心；width=60% 或 width=300（磅）；autofit 按内容
        var autofit = table.Attrs.Has("autofit");
        double tableWidth = _textWidth;
        var widthAttr = table.Attrs["width"];
        if (widthAttr != null && widthAttr.EndsWith('%') &&
            double.TryParse(widthAttr[..^1], NumberStyles.Float, CultureInfo.InvariantCulture, out var percent))
        {
            tableWidth = _textWidth * percent / 100;
        }
        else if (widthAttr != null)
        {
            tableWidth = MdAttrs.Points(widthAttr);
        }

        var widths = ColumnWidths(table.Attrs["widths"], columns, tableWidth);

        var tblPr = new XElement(W + "tblPr");
        if (styleId != null)
        {
            tblPr.Add(new XElement(W + "tblStyle", Attr("val", styleId)));
        }

        tblPr.Add(autofit
            ? new XElement(W + "tblW", Attr("w", "0"), Attr("type", "auto"))
            : widthAttr == null
                ? new XElement(W + "tblW", Attr("w", "5000"), Attr("type", "pct"))
                : new XElement(W + "tblW", Attr("w", ((int)(tableWidth * Twips)).ToString(CultureInfo.InvariantCulture)), Attr("type", "dxa")));
        if (table.Attrs["align"] is { } align)
        {
            tblPr.Add(new XElement(W + "jc", Attr("val", Justification(align))));
        }

        // borders=threeLine / borders=all:0.5,top:1.5,left:none …（border=none 是旧写法）；只写点名的边，其余沿用表格样式
        var borderSpec = (table.Attrs["borders"] ?? table.Attrs["border"]) is { } borders ? BorderSpec.Parse(borders).Sides : null;
        if (borderSpec != null)
        {
            var tblBorders = new XElement(W + "tblBorders");
            foreach (var side in new[] { "top", "left", "bottom", "right", "insideH", "insideV" })
            {
                if (borderSpec.TryGetValue(side, out var line))
                {
                    tblBorders.Add(BorderSpec.Xml(W + side, line));
                }
            }

            if (tblBorders.HasElements)
            {
                tblPr.Add(tblBorders);
            }
        }

        var headerLine = borderSpec != null && borderSpec.TryGetValue("header", out var underHeader) && underHeader.On ? underHeader : null;
        tblPr.Add(new XElement(W + "tblLayout", Attr("type", "autofit")));
        if (table.Attrs["cellpadding"] is { } padding)
        {
            var twips = TwipsOf(padding);
            tblPr.Add(new XElement(W + "tblCellMar", new[] { "top", "left", "bottom", "right" }
                .Select(side => new XElement(W + side, Attr("w", twips), Attr("type", "dxa")))));
        }

        var banded = table.Attrs["banded"] is not ("0" or "false");
        tblPr.Add(new XElement(W + "tblLook",
            Attr("firstRow", headerRows > 0 ? "1" : "0"), Attr("lastRow", "0"), Attr("firstColumn", "0"), Attr("lastColumn", "0"),
            Attr("noHBand", banded ? "0" : "1"), Attr("noVBand", "1")));

        var tbl = new XElement(W + "tbl", tblPr,
            new XElement(W + "tblGrid", widths.Select(w => new XElement(W + "gridCol", Attr("w", ((int)(w * Twips)).ToString(CultureInfo.InvariantCulture))))));

        var tableRunStyle = MdStyle.Plain.With(RunAttrs(table.Attrs));
        // 默认的浅灰表头只配 Table Grid 的网格线；去掉了内部竖线的（三线表、无框表）不加底纹
        var openLook = borderSpec != null && borderSpec.TryGetValue("insideV", out var insideV) && !insideV.On;
        var headerFill = table.Attrs["headerfill"] ?? (plainGrid && !openLook ? "F2F2F2" : null);
        var headerColor = table.Attrs["headercolor"];

        for (var r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            var isHeader = r < headerRows;
            var tr = new XElement(W + "tr");
            var trPr = new XElement(W + "trPr");
            if (isHeader)
            {
                trPr.Add(new XElement(W + "tblHeader"));
            }

            if (table.Attrs["rowheight"] is { } rowHeight)
            {
                trPr.Add(new XElement(W + "trHeight", Attr("val", TwipsOf(rowHeight)), Attr("hRule", "atLeast")));
            }

            if (trPr.HasElements)
            {
                tr.Add(trPr);
            }

            for (var c = 0; c < columns; c++)
            {
                var cell = c < row.Count ? row[c] : new MdCell([[]], false, false);
                if (cell.MergeLeft)
                {
                    continue;
                }

                var span = 1;
                while (c + span < row.Count && row[c + span].MergeLeft)
                {
                    span++;
                }

                var width = widths.Skip(c).Take(span).Sum();
                var tcPr = new XElement(W + "tcPr", new XElement(W + "tcW", Attr("w", ((int)(width * Twips)).ToString(CultureInfo.InvariantCulture)), Attr("type", "dxa")));
                if (span > 1)
                {
                    tcPr.Add(new XElement(W + "gridSpan", Attr("val", span.ToString(CultureInfo.InvariantCulture))));
                }

                // 纵向合并：本格是 ^ 则接续上面；下面一行同列是 ^ 则本格是合并区域的开始
                if (cell.MergeUp)
                {
                    tcPr.Add(new XElement(W + "vMerge"));
                }
                else if (r + 1 < table.Rows.Count && c < table.Rows[r + 1].Count && table.Rows[r + 1][c].MergeUp)
                {
                    tcPr.Add(new XElement(W + "vMerge", Attr("val", "restart")));
                }

                // 三线表中间那条：表头最后一行（没有表头时是第一行）的下边
                if (headerLine != null && r == Math.Max(headerRows, 1) - 1)
                {
                    tcPr.Add(new XElement(W + "tcBorders", BorderSpec.Xml(W + "bottom", headerLine)));
                }

                if (isHeader && headerFill != null)
                {
                    tcPr.Add(Shading(headerFill));
                }

                if (table.Attrs["valign"] is { } valign)
                {
                    tcPr.Add(new XElement(W + "vAlign", Attr("val", valign is "middle" ? "center" : valign)));
                }

                var tc = new XElement(W + "tc", tcPr);
                var paragraphs = cell.MergeUp || cell.Paragraphs.Count == 0 ? [[]] : cell.Paragraphs;
                var runStyle = isHeader && plainGrid ? tableRunStyle with { Bold = tableRunStyle.Bold ?? true } : tableRunStyle;
                if (isHeader && headerColor != null)
                {
                    runStyle = runStyle with { Color = headerColor };
                }

                foreach (var content in paragraphs)
                {
                    var p = new XElement(W + "p");
                    var cellAlign = c < table.Aligns.Count ? table.Aligns[c] : null;
                    if (cellAlign != null)
                    {
                        p.Add(new XElement(W + "pPr", new XElement(W + "jc", Attr("val", Justification(cellAlign)))));
                    }

                    foreach (var element in Inlines(content, runStyle, p))
                    {
                        p.Add(element);
                    }

                    tc.Add(p);
                }

                tr.Add(tc);
            }

            tbl.Add(tr);
        }

        yield return tbl;
    }

    private static List<double> ColumnWidths(string? spec, int columns, double total)
    {
        if (spec != null)
        {
            var parts = spec.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            if (parts.Length == columns)
            {
                if (parts.All(p => p.EndsWith('%')))
                {
                    var percents = parts.Select(p => double.Parse(p[..^1], CultureInfo.InvariantCulture)).ToList();
                    var sum = percents.Sum();
                    return percents.Select(p => total * p / sum).ToList();
                }

                var points = parts.Select(MdAttrs.Points).ToList();
                return points;
            }
        }

        return Enumerable.Repeat(total / columns, columns).ToList();
    }

    // ---------------- 行内 ----------------

    private IEnumerable<XElement> Inlines(IEnumerable<MdInline> inlines, MdStyle baseStyle, XElement paragraph)
    {
        foreach (var inline in inlines)
        {
            switch (inline)
            {
                case MdText text:
                    foreach (var run in TextRuns(text.Text, RunProps(Merge(baseStyle, text.Style))))
                    {
                        yield return run;
                    }

                    break;
                case MdLink link:
                    yield return Hyperlink(link, baseStyle, paragraph);
                    break;
                case MdInlineMath math:
                    yield return new XElement(Ns.M + "oMath", MathRun(math.Latex));
                    break;
                case MdImage image:
                    foreach (var element in Image(image))
                    {
                        yield return element;
                    }

                    break;
                case MdChart chart:
                    yield return Chart(chart);
                    break;
                case MdField field:
                    foreach (var run in Field(field.Code, RunProps(Merge(baseStyle, field.Style))))
                    {
                        yield return run;
                    }

                    break;
                case MdBreak br:
                    yield return new XElement(W + "r", br.Kind == "line"
                        ? new XElement(W + "br")
                        : new XElement(W + "br", Attr("type", br.Kind)));
                    break;
                case MdBookmark bookmark:
                    var id = (++_bookmarkId).ToString(CultureInfo.InvariantCulture);
                    yield return new XElement(W + "bookmarkStart", Attr("id", id), Attr("name", bookmark.Name));
                    foreach (var element in Inlines(bookmark.Content ?? [], baseStyle, paragraph))
                    {
                        yield return element;
                    }

                    yield return new XElement(W + "bookmarkEnd", Attr("id", id));
                    break;
                case MdFootnote note:
                    var name = NewPlaceholder(note.Endnote ? "endnote" : "footnote", "", note.Content);
                    var noteId = (++_bookmarkId).ToString(CultureInfo.InvariantCulture);
                    yield return new XElement(W + "bookmarkStart", Attr("id", noteId), Attr("name", name));
                    yield return new XElement(W + "bookmarkEnd", Attr("id", noteId));
                    break;
            }
        }
    }

    private static MdStyle Merge(MdStyle baseStyle, MdStyle style) => new()
    {
        Bold = style.Bold ?? baseStyle.Bold,
        Italic = style.Italic ?? baseStyle.Italic,
        Underline = style.Underline ?? baseStyle.Underline,
        Strike = style.Strike ?? baseStyle.Strike,
        DoubleStrike = style.DoubleStrike ?? baseStyle.DoubleStrike,
        Superscript = style.Superscript || baseStyle.Superscript,
        Subscript = style.Subscript || baseStyle.Subscript,
        Code = style.Code || baseStyle.Code,
        Color = style.Color ?? baseStyle.Color,
        Highlight = style.Highlight ?? baseStyle.Highlight,
        Shading = style.Shading ?? baseStyle.Shading,
        Size = style.Size ?? baseStyle.Size,
        Font = style.Font ?? baseStyle.Font,
        EastAsiaFont = style.EastAsiaFont ?? baseStyle.EastAsiaFont,
        Caps = style.Caps ?? baseStyle.Caps,
        SmallCaps = style.SmallCaps ?? baseStyle.SmallCaps,
        Hidden = style.Hidden ?? baseStyle.Hidden,
        CharStyle = style.CharStyle ?? baseStyle.CharStyle,
        Spacing = style.Spacing ?? baseStyle.Spacing,
    };

    private XElement Hyperlink(MdLink link, MdStyle baseStyle, XElement paragraph)
    {
        var element = new XElement(W + "hyperlink");
        if (link.Target.StartsWith('#'))
        {
            element.Add(Attr("anchor", link.Target[1..]));
        }
        else
        {
            var id = $"rIdLink{++_relId}";
            var target = link.Target;
            if (!target.Contains(':') && !target.StartsWith("//", StringComparison.Ordinal) && target.Contains('@'))
            {
                target = "mailto:" + target;
            }

            _rels.Add(Rel(id, Ns.HyperlinkRel, target, external: true));
            element.Add(new XAttribute(Ns.R + "id", id), Attr("history", "1"));
        }

        var style = baseStyle with { CharStyle = baseStyle.CharStyle ?? "Hyperlink" };
        foreach (var child in Inlines(link.Content, style, paragraph))
        {
            element.Add(child);
        }

        return element;
    }

    private IEnumerable<XElement> Field(string code, XElement? rPr)
    {
        XElement Run(params object[] content) => new(W + "r", rPr != null ? new XElement(rPr) : null, content);
        yield return Run(new XElement(W + "fldChar", Attr("fldCharType", "begin"), Attr("dirty", "true")));
        yield return Run(new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), $" {code} "));
        yield return Run(new XElement(W + "fldChar", Attr("fldCharType", "separate")));
        yield return Run(new XElement(W + "t", "1"));
        yield return Run(new XElement(W + "fldChar", Attr("fldCharType", "end")));
    }

    private IEnumerable<XElement> Image(MdImage image)
    {
        var path = ResolvePath(image.Path);
        var data = File.ReadAllBytes(path);
        var info = ImageInfo.Read(data);
        if (info == null)
        {
            // SVG、EMF、TIFF 等交给 Word 自己插入
            var name = NewPlaceholder("image", path, null, image.Attrs);
            var id = (++_bookmarkId).ToString(CultureInfo.InvariantCulture);
            return [new XElement(W + "bookmarkStart", Attr("id", id), Attr("name", name)), new XElement(W + "bookmarkEnd", Attr("id", id))];
        }

        var (width, height) = ImageSize(info.WidthPoints, info.HeightPoints, image.Attrs, _textWidth);
        var mediaName = $"image{_tag}{_media.Count + 1}.{info.Extension}";
        _media.Add((mediaName, info.ContentType, data));
        var relId = $"rIdImg{_media.Count}";
        _rels.Add(Rel(relId, Ns.ImageRel, $"media/{mediaName}"));

        var cx = (long)(width * Emu);
        var cy = (long)(height * Emu);
        var docPrId = ++_drawingId;
        return [new XElement(W + "r", new XElement(W + "drawing",
            new XElement(Ns.Wp + "inline", new XAttribute("distT", 0), new XAttribute("distB", 0), new XAttribute("distL", 0), new XAttribute("distR", 0),
                new XElement(Ns.Wp + "extent", new XAttribute("cx", cx), new XAttribute("cy", cy)),
                new XElement(Ns.Wp + "docPr", new XAttribute("id", docPrId), new XAttribute("name", $"Picture {docPrId}"),
                    new XAttribute("descr", image.Alt)),
                new XElement(Ns.Wp + "cNvGraphicFramePr", new XElement(Ns.A + "graphicFrameLocks", new XAttribute("noChangeAspect", 1))),
                new XElement(Ns.A + "graphic",
                    new XElement(Ns.A + "graphicData", new XAttribute("uri", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
                        new XElement(Ns.Pic + "pic",
                            new XElement(Ns.Pic + "nvPicPr",
                                new XElement(Ns.Pic + "cNvPr", new XAttribute("id", 0), new XAttribute("name", Path.GetFileName(path))),
                                new XElement(Ns.Pic + "cNvPicPr")),
                            new XElement(Ns.Pic + "blipFill",
                                new XElement(Ns.A + "blip", new XAttribute(Ns.R + "embed", relId)),
                                new XElement(Ns.A + "stretch", new XElement(Ns.A + "fillRect"))),
                            new XElement(Ns.Pic + "spPr",
                                new XElement(Ns.A + "xfrm",
                                    new XElement(Ns.A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                                    new XElement(Ns.A + "ext", new XAttribute("cx", cx), new XAttribute("cy", cy))),
                                new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst")))))))))];
    }

    /// <summary>嵌入式图表：图表部件在 <see cref="Build"/> 里加进包。</summary>
    private XElement Chart(MdChart chart)
    {
        _charts.Add(chart);
        var relId = $"rIdChart{_charts.Count}";
        var n = $"{_tag}{_charts.Count}";
        _rels.Add(Rel(relId, chart.Modern ? Ns.ChartExRel : Ns.ChartRel, chart.Modern ? $"charts/chartEx{n}.xml" : $"charts/chart{n}.xml"));
        var cx = (long)(chart.Width * Emu);
        var cy = (long)(chart.Height * Emu);
        var docPrId = ++_drawingId;
        XNamespace c = chart.Modern ? Ns.Cx : Ns.C;
        return new XElement(W + "r", new XElement(W + "drawing",
            new XElement(Ns.Wp + "inline", new XAttribute("distT", 0), new XAttribute("distB", 0), new XAttribute("distL", 0), new XAttribute("distR", 0),
                new XElement(Ns.Wp + "extent", new XAttribute("cx", cx), new XAttribute("cy", cy)),
                new XElement(Ns.Wp + "effectExtent", new XAttribute("l", 0), new XAttribute("t", 0), new XAttribute("r", 0), new XAttribute("b", 0)),
                new XElement(Ns.Wp + "docPr", new XAttribute("id", docPrId), new XAttribute("name", $"Chart {docPrId}"),
                    chart.Description.Length > 0 ? new XAttribute("descr", chart.Description) : null),
                new XElement(Ns.Wp + "cNvGraphicFramePr"),
                new XElement(Ns.A + "graphic",
                    new XElement(Ns.A + "graphicData", new XAttribute("uri", c.NamespaceName),
                        new XElement(c + "chart", new XAttribute(XNamespace.Xmlns + (chart.Modern ? "cx" : "c"), c.NamespaceName), new XAttribute(Ns.R + "id", relId)))))));
    }

    /// <summary>图片大小：给了宽或高就按比例算另一边；都没给时用自然大小，超出版心宽度就等比缩小。</summary>
    public static (double Width, double Height) ImageSize(double naturalWidth, double naturalHeight, MdAttrs attrs, double textWidth)
    {
        var ratio = naturalHeight / Math.Max(naturalWidth, 1);
        double width, height;
        var widthAttr = attrs["width"];
        var heightAttr = attrs["height"];
        if (widthAttr != null && widthAttr.EndsWith('%'))
        {
            width = textWidth * double.Parse(widthAttr[..^1], CultureInfo.InvariantCulture) / 100;
            height = heightAttr != null ? MdAttrs.Points(heightAttr) : width * ratio;
        }
        else if (widthAttr != null)
        {
            width = MdAttrs.Points(widthAttr);
            height = heightAttr != null ? MdAttrs.Points(heightAttr) : width * ratio;
        }
        else if (heightAttr != null)
        {
            height = MdAttrs.Points(heightAttr);
            width = height / ratio;
        }
        else
        {
            width = naturalWidth;
            height = naturalHeight;
            if (width > textWidth)
            {
                width = textWidth;
                height = width * ratio;
            }
        }

        return (width, height);
    }

    private string ResolvePath(string path)
    {
        if (path.StartsWith("file:///", StringComparison.OrdinalIgnoreCase))
        {
            path = Uri.UnescapeDataString(path[8..]);
        }

        if (path.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || path.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
        {
            throw new McpException($"Images must be local files; download '{path}' first.");
        }

        var full = Path.IsPathRooted(path) || _baseDirectory == null ? Path.GetFullPath(path) : Path.GetFullPath(Path.Combine(_baseDirectory, path));
        return File.Exists(full) ? full : throw new McpException($"Image not found: {full}");
    }

    private static IEnumerable<XElement> TextRuns(string text, XElement? rPr)
    {
        // 制表符、换行要拆成单独的元素。模型会照 Word 的习惯用 \v（Shift+Enter 手动换行）或 U+2028 换行；
        // XML 不允许的其他控制字符去掉，否则整段插入失败
        if (text.Any(c => c < ' ' && c is not ('\t' or '\n' or '\v')))
        {
            text = new string(text.Where(c => c >= ' ' || c is '\t' or '\n' or '\v').ToArray());
        }

        var start = 0;
        var content = new List<XElement>();
        for (var i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] is not ('\t' or '\n' or '\v' or '\u2028'))
            {
                continue;
            }

            if (i > start)
            {
                content.Add(new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text[start..i]));
            }

            if (i < text.Length)
            {
                content.Add(text[i] == '\t' ? new XElement(W + "tab") : new XElement(W + "br"));
            }

            start = i + 1;
        }

        if (content.Count > 0)
        {
            yield return new XElement(W + "r", rPr != null ? new XElement(rPr) : null, content);
        }
    }

    private XElement? RunProps(MdStyle style)
    {
        // 顺序按 CT_RPr 的 schema
        var rPr = new XElement(W + "rPr");
        if (style.CharStyle != null && _styles.Get(style.CharStyle, "character") is { } charStyle)
        {
            rPr.Add(new XElement(W + "rStyle", Attr("val", charStyle)));
        }

        var font = style.Code ? style.Font ?? "Consolas" : style.Font;
        if (font != null || style.EastAsiaFont != null)
        {
            var fonts = new XElement(W + "rFonts");
            if (font != null)
            {
                fonts.Add(Attr("ascii", font), Attr("hAnsi", font), Attr("cs", font));
            }

            var eastAsia = style.EastAsiaFont ?? (font != null && IsCjkFont(font) ? font : null);
            if (eastAsia != null)
            {
                fonts.Add(Attr("eastAsia", eastAsia));
            }

            rPr.Add(fonts);
        }

        Toggle(rPr, "b", style.Bold);
        Toggle(rPr, "bCs", style.Bold);
        Toggle(rPr, "i", style.Italic);
        Toggle(rPr, "iCs", style.Italic);
        Toggle(rPr, "caps", style.Caps);
        Toggle(rPr, "smallCaps", style.SmallCaps);
        Toggle(rPr, "strike", style.Strike);
        Toggle(rPr, "dstrike", style.DoubleStrike);
        if (style.Code)
        {
            rPr.Add(new XElement(W + "noProof"));
        }

        Toggle(rPr, "vanish", style.Hidden);
        if (style.Color != null)
        {
            rPr.Add(Color(style.Color));
        }

        if (style.Spacing is { } spacing)
        {
            rPr.Add(new XElement(W + "spacing", Attr("val", ((int)Math.Round(spacing * Twips)).ToString(CultureInfo.InvariantCulture))));
        }

        if (style.Size is { } size)
        {
            var half = ((int)Math.Round(size * 2)).ToString(CultureInfo.InvariantCulture);
            rPr.Add(new XElement(W + "sz", Attr("val", half)), new XElement(W + "szCs", Attr("val", half)));
        }

        if (style.Highlight != null)
        {
            if (Highlights.TryGetValue(style.Highlight, out var highlight))
            {
                rPr.Add(new XElement(W + "highlight", Attr("val", highlight)));
            }
            else if (Hex(style.Highlight) != null)
            {
                // 任意颜色的高亮用底纹实现
                style = style with { Shading = style.Shading ?? style.Highlight };
            }
        }

        if (style.Underline != null)
        {
            rPr.Add(new XElement(W + "u", Attr("val", style.Underline)));
        }

        if (style.Shading != null || style.Code)
        {
            rPr.Add(Shading(style.Shading ?? "F2F2F2"));
        }

        if (style.Superscript || style.Subscript)
        {
            rPr.Add(new XElement(W + "vertAlign", Attr("val", style.Superscript ? "superscript" : "subscript")));
        }

        return rPr.HasElements ? rPr : null;
    }

    private static void Toggle(XElement rPr, string name, bool? value)
    {
        if (value is { } on)
        {
            rPr.Add(on ? new XElement(W + name) : new XElement(W + name, Attr("val", "0")));
        }
    }

    private static XElement Color(string value)
    {
        var key = value.Trim();
        if (ThemeColors.TryGetValue(key, out var themeHex))
        {
            var theme = key.ToLowerInvariant() switch
            {
                "dark1" => "text1",
                "light1" => "background1",
                "dark2" => "text2",
                "light2" => "background2",
                var k => k,
            };
            return new XElement(W + "color", Attr("val", themeHex), Attr("themeColor", theme));
        }

        return new XElement(W + "color", Attr("val", Hex(value) ?? throw new McpException($"Invalid color '{value}'. Use #RRGGBB, a color name or accent1…accent6.")));
    }

    /// <summary>#RRGGBB、#RGB 或颜色名 → RRGGBB；不是颜色时为 null。</summary>
    public static string? Hex(string value)
    {
        var text = value.Trim();
        if (NamedColors.TryGetValue(text, out var named))
        {
            return named;
        }

        if (ThemeColors.TryGetValue(text, out var theme))
        {
            return theme;
        }

        text = text.TrimStart('#');
        if (text.Length == 3)
        {
            text = string.Concat(text.Select(c => new string(c, 2)));
        }

        return text.Length == 6 && int.TryParse(text, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _) ? text.ToUpperInvariant() : null;
    }

    private static bool IsCjkFont(string font) => CjkFonts.Contains(font) || font.Any(c => c > 0x2E80);

    private static XAttribute Attr(string name, string value) => new(W + name, value);

    // ---------------- 列表 ----------------

    private sealed record ListPlan(int NumId, int Level, bool Continue)
    {
        public const int Hanging = 420;

        public int Indent => (Level + 1) * Hanging;
    }

    /// <summary>
    /// 给列表段落分配编号定义：连续的列表段落是一个列表，被其它块隔开就重新开始。
    /// 每个列表一套多级定义，各级用项目符号还是编号由该级第一项决定。
    /// </summary>
    private Dictionary<int, ListPlan> PlanLists(List<MdBlock> blocks)
    {
        var plans = new Dictionary<int, ListPlan>();
        var i = 0;
        while (i < blocks.Count)
        {
            if (blocks[i] is not MdPara { Kind: MdParaKind.Bullet or MdParaKind.Numbered })
            {
                i++;
                continue;
            }

            var levels = new Dictionary<int, (bool Bullet, MdAttrs Attrs)>();
            var numId = ++_listId + 900;
            for (; i < blocks.Count && blocks[i] is MdPara { Kind: MdParaKind.Bullet or MdParaKind.Numbered or MdParaKind.ListContinue } item; i++)
            {
                if (item.Kind == MdParaKind.ListContinue)
                {
                    plans[i] = new ListPlan(numId, item.Level, Continue: true);
                    continue;
                }

                var bullet = item.Kind == MdParaKind.Bullet;
                if (levels.TryGetValue(item.Level, out var known) && known.Bullet != bullet && item.Level == 0)
                {
                    // 顶层由编号换成项目符号（或反过来）：另起一个列表
                    break;
                }

                levels.TryAdd(item.Level, (bullet, item.Attrs));
                plans[i] = new ListPlan(numId, item.Level, Continue: false);
            }

            AddNumbering(numId, levels);
        }

        return plans;
    }

    private void AddNumbering(int numId, Dictionary<int, (bool Bullet, MdAttrs Attrs)> used)
    {
        var abstractId = numId;
        var abs = new XElement(W + "abstractNum", Attr("abstractNumId", abstractId.ToString(CultureInfo.InvariantCulture)),
            new XElement(W + "multiLevelType", Attr("val", "hybridMultilevel")));
        string[] bullets = ["•", "◦", "▪"];
        for (var level = 0; level < 9; level++)
        {
            var bullet = used.TryGetValue(level, out var info) ? info.Bullet : used.GetValueOrDefault(0).Bullet;
            var attrs = info.Attrs ?? MdAttrs.None;
            var (format, text) = bullet
                ? ("bullet", bullets[level % 3])
                : ListFormat.Parse(attrs["format"], level);
            var start = int.TryParse(attrs["start"], out var s) ? s : 1;
            var lvl = new XElement(W + "lvl", Attr("ilvl", level.ToString(CultureInfo.InvariantCulture)),
                new XElement(W + "start", Attr("val", start.ToString(CultureInfo.InvariantCulture))),
                new XElement(W + "numFmt", Attr("val", format)),
                new XElement(W + "lvlText", Attr("val", text)),
                new XElement(W + "lvlJc", Attr("val", "left")),
                new XElement(W + "pPr", new XElement(W + "ind",
                    Attr("left", ((level + 1) * ListPlan.Hanging).ToString(CultureInfo.InvariantCulture)),
                    Attr("hanging", ListPlan.Hanging.ToString(CultureInfo.InvariantCulture)))));
            if (bullet)
            {
                lvl.Add(new XElement(W + "rPr", new XElement(W + "rFonts", Attr("hint", "default"))));
            }

            abs.Add(lvl);
        }

        _abstractNums.Add(abs);
        _nums.Add(new XElement(W + "num", Attr("numId", numId.ToString(CultureInfo.InvariantCulture)),
            new XElement(W + "abstractNumId", Attr("val", abstractId.ToString(CultureInfo.InvariantCulture)))));
    }
}

/// <summary>
/// 编号格式：format="1." "(1)" "a)" "A." "i." "I." "①" "一、" "（一）" "第1章" "第一条"……
/// 其中的数字记号决定编号样式，其余字符原样作为前后缀。没有给出时按级别轮换 1. / a. / i.。
/// </summary>
internal static class ListFormat
{
    public static (string NumFmt, string LvlText) Parse(string? format, int level)
    {
        var placeholder = $"%{level + 1}";
        if (string.IsNullOrWhiteSpace(format))
        {
            return (level % 3) switch
            {
                0 => ("decimal", placeholder + "."),
                1 => ("lowerLetter", placeholder + "."),
                _ => ("lowerRoman", placeholder + "."),
            };
        }

        (string Token, string NumFmt)[] tokens =
        [
            ("1", "decimal"), ("01", "decimalZero"), ("一", "chineseCounting"), ("壹", "chineseLegalSimplified"), ("①", "decimalEnclosedCircle"),
            ("甲", "ideographTraditional"), ("a", "lowerLetter"), ("A", "upperLetter"), ("i", "lowerRoman"), ("I", "upperRoman"),
        ];
        foreach (var (token, numFmt) in tokens)
        {
            var index = format.IndexOf(token, StringComparison.Ordinal);
            if (index >= 0)
            {
                return (numFmt, format[..index] + placeholder + format[(index + token.Length)..]);
            }
        }

        return ("decimal", format + placeholder);
    }
}
