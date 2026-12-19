using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace WordMcp.OpenXml;

/// <summary>
/// 把 Range.WordOpenXML 读出的包解析成 <see cref="DocModel"/>：一次 COM 调用拿到全部内容，之后全在内存里处理。
/// 逐段走 COM 读一段要好几毫秒（实测 300 段 7 秒以上），整篇取 XML 只要几十毫秒。
/// 段落编号与 Word 的 Paragraphs 集合逐一对应：表格每行末尾的行尾标记在 Word 里也算一段。
/// </summary>
internal sealed class DocReader
{
    private static readonly XNamespace W = Ns.W;

    private readonly FlatOpc _package;
    private readonly string _part;
    private readonly StyleSheet _styles;
    private readonly Numbering _numbering;
    private readonly Dictionary<string, string> _footnotes;
    private readonly Dictionary<string, string> _endnotes;
    private readonly Dictionary<string, (string Text, string? Author)> _comments;
    private readonly Dictionary<string, int> _commentOrder = [];
    private readonly List<string> _sectionTypes;
    private readonly DocModel _model = new();
    private readonly Stack<FieldState> _fields = new();

    private int _paragraph;
    private int _section;
    private int _inline;
    private readonly Dictionary<string, int> _kindCounts = [];
    private int _currentTable;

    private sealed class FieldState
    {
        public StringBuilder Code { get; } = new();
        public bool InResult { get; set; }
        public int Paragraph { get; set; }
        public int ResultStart { get; set; } = -1;
        public InlineBuilder? Builder { get; set; }
    }

    private DocReader(FlatOpc package, string part)
    {
        _package = package;
        _part = part;
        _styles = new StyleSheet(package.Related(Ns.StylesRel) is { } styles ? package.Xml(styles) : null);
        _numbering = new Numbering(package.Related(Ns.NumberingRel) is { } numbering ? package.Xml(numbering) : null);
        _footnotes = Notes(Ns.FootnotesRel, "footnote");
        _endnotes = Notes(Ns.EndnotesRel, "endnote");
        _comments = Comments();
        _sectionTypes = [];
    }

    public StyleSheet Styles => _styles;

    /// <summary>解析正文（或页眉页脚等其他故事的）XML 包。</summary>
    public static DocModel Read(FlatOpc package) => Read(package, out _);

    public static DocModel Read(FlatOpc package, out StyleSheet styles)
    {
        var reader = new DocReader(package, FlatOpc.DocumentPart);
        styles = reader._styles;
        return reader.Run();
    }

    private DocModel Run()
    {
        var body = _package.Xml(_part)?.Root?.Element(W + "body") ?? throw new McpException("The document XML has no body.");

        // 每个分节符所在段落记的是"上一节"的设置，分节符的类型（下一节怎么开始）写在下一节的 sectPr 里
        foreach (var sectPr in body.Descendants(W + "sectPr"))
        {
            _sectionTypes.Add(sectPr.Element(W + "type").Val() ?? "nextPage");
        }

        foreach (var element in body.Elements())
        {
            ReadBlock(element, _model.Blocks, nested: false);
        }

        _model.ParagraphCount = _paragraph;
        return _model;
    }

    private void ReadBlock(XElement element, List<Block> into, bool nested)
    {
        if (element.Name == W + "p")
        {
            into.Add(ReadParagraph(element));
        }
        else if (element.Name == W + "tbl")
        {
            into.Add(ReadTable(element, nested));
        }
        else if (element.Name == W + "sdt" || element.Name == W + "customXml")
        {
            var content = element.Name == W + "sdt" ? element.Element(W + "sdtContent") : element;
            foreach (var child in content?.Elements() ?? [])
            {
                ReadBlock(child, into, nested);
            }
        }
    }

    private TableBlock ReadTable(XElement tbl, bool nested)
    {
        var number = 0;
        if (!nested)
        {
            number = _model.Tables.Count + 1;
            _currentTable = number;
        }

        var styleId = tbl.Element(W + "tblPr")?.Element(W + "tblStyle").Val();
        var table = new TableBlock
        {
            Number = number,
            Nested = nested,
            First = _paragraph + 1,
            Style = styleId != null ? _styles.DisplayName(styleId) : null,
        };
        if (!nested)
        {
            _model.Tables.Add(table);
        }

        foreach (var tr in RowsOf(tbl))
        {
            var row = new List<Cell>();
            foreach (var tc in CellsOf(tr))
            {
                var tcPr = tc.Element(W + "tcPr");
                var vMerge = tcPr?.Element(W + "vMerge");
                var cell = new Cell
                {
                    Span = int.TryParse(tcPr?.Element(W + "gridSpan").Val(), out var span) ? span : 1,
                    VMerge = vMerge == null ? null : vMerge.Val() ?? "continue",
                };
                foreach (var child in tc.Elements())
                {
                    ReadBlock(child, cell.Blocks, nested: true);
                }

                row.Add(cell);
            }

            table.Rows.Add(row);

            // 行尾标记
            _paragraph++;
        }

        table.Last = _paragraph;
        table.Borders = TableBorders(tbl);
        if (!nested)
        {
            _currentTable = 0;
        }

        return table;
    }

    /// <summary>表格级边框，加上第一行每格都有的下边线（三线表中间那条，记作 header）。</summary>
    private static string? TableBorders(XElement tbl)
    {
        var items = new List<string>();
        if (tbl.Element(W + "tblPr")?.Element(W + "tblBorders") is { } borders)
        {
            foreach (var side in borders.Elements())
            {
                var name = side.Name.LocalName switch
                {
                    "start" => "left",
                    "end" => "right",
                    var other => other,
                };
                items.Add($"{name}:{BorderText(side)}");
            }
        }

        // 第二行的下边线也一样时只是普通的格线（逐格设了边框的网格），不算表头线
        string? RowBottom(XElement? row)
        {
            var bottoms = row == null ? [] : CellsOf(row)
                .Select(tc => tc.Element(W + "tcPr")?.Element(W + "tcBorders")?.Element(W + "bottom")).ToList();
            return bottoms.Count > 0 && bottoms.All(b => b != null) && bottoms.Select(b => BorderText(b!)).Distinct().Count() == 1
                ? BorderText(bottoms[0]!)
                : null;
        }

        var rows = RowsOf(tbl).Take(2).ToList();
        if (RowBottom(rows.FirstOrDefault()) is { } header && (rows.Count < 2 || RowBottom(rows[1]) != header))
        {
            items.Add($"header:{header}");
        }

        return items.Count > 0 ? string.Join(',', items) : null;
    }

    // 行、格可能包在内容控件或 customXml 里
    private static IEnumerable<XElement> RowsOf(XElement tbl) => Unwrap(tbl, W + "tr");

    private static IEnumerable<XElement> CellsOf(XElement tr) => Unwrap(tr, W + "tc");

    private static IEnumerable<XElement> Unwrap(XElement parent, XName name)
    {
        foreach (var child in parent.Elements())
        {
            if (child.Name == name)
            {
                yield return child;
            }
            else if (child.Name == W + "sdt" || child.Name == W + "customXml")
            {
                var content = child.Name == W + "sdt" ? child.Element(W + "sdtContent") : child;
                foreach (var inner in content == null ? [] : Unwrap(content, name))
                {
                    yield return inner;
                }
            }
        }
    }

    private Para ReadParagraph(XElement p)
    {
        var index = ++_paragraph;
        var pPr = p.Element(W + "pPr");
        var styleId = pPr?.Element(W + "pStyle").Val() ?? _styles.Default("paragraph")?.Id;

        int? outline = int.TryParse(pPr?.Element(W + "outlineLvl").Val(), out var direct) ? direct : _styles.OutlineLevel(styleId);
        int? heading = outline is >= 0 and <= 8 ? outline + 1 : null;

        // 编号：段落直接设置的优先，其次是样式（含 basedOn 链）上的；numId 0 表示取消编号
        var numPr = pPr?.Element(W + "numPr");
        var numId = numPr?.Element(W + "numId").Val();
        var level = int.TryParse(numPr?.Element(W + "ilvl").Val(), out var ilvl) ? ilvl : (int?)null;
        if (numId == null && _styles.StyleNumbering(styleId) is { } inherited)
        {
            numId = inherited.NumId;
            level ??= inherited.Level;
        }

        bool? bullet = null;
        string? number = null;
        if (numId != null && _numbering.Exists(numId))
        {
            var label = _numbering.Next(numId, level ?? 0);
            bullet = _numbering.IsBullet(numId, level ?? 0);
            number = bullet == true || label.Length == 0 ? null : label;
        }

        // 正好包住整段的书签（写入时的 {#name}）读成段落属性，不在段首插 [[#name]]
        string? paragraphBookmark = null;
        var content = p.Elements().Where(e => e.Name != W + "pPr").ToList();
        if (content.FirstOrDefault() is { } first && first.Name == W + "bookmarkStart" && first.Val("name") is { } mark && !mark.StartsWith('_'))
        {
            var id = first.Val("id");
            var end = content.FindLastIndex(e => e.Name == W + "bookmarkEnd" && e.Val("id") == id);
            if (end > 0 && content.Skip(end + 1).All(e => e.Name.LocalName is "bookmarkEnd" or "bookmarkStart" or "proofErr"))
            {
                paragraphBookmark = mark;
            }
        }

        var builder = new InlineBuilder();
        foreach (var child in p.Elements())
        {
            if (paragraphBookmark != null && child == content[0])
            {
                continue;
            }

            ReadInline(child, builder, Fmt.Plain, index);
        }

        var para = new Para
        {
            Index = index,
            StyleId = styleId,
            Style = _styles.DisplayName(styleId),
            Heading = heading,
            Bullet = heading == null ? bullet : null,
            ListLevel = level ?? 0,
            Number = number,
            Align = pPr?.Element(W + "jc").Val() switch
            {
                "center" => "center",
                "right" or "end" => "right",
                "both" => "justify",
                "distribute" => "distribute",
                _ => null,
            },
            Layout = Layout(pPr, bullet != null, styleId),
            Table = _currentTable,
            Shaded = pPr?.Element(W + "shd").Val("fill") is { } fill && fill != "auto" && fill != "FFFFFF",
            Bookmark = paragraphBookmark,
        };

        // 段落里开始、到段落结束还没结束的域（目录等跨段的域）
        para.FieldStart = _fields.Reverse().FirstOrDefault(f => f.Paragraph == index && f.Builder == builder)?.Code.ToString().Trim();
        foreach (var field in _fields)
        {
            if (field.Builder == builder)
            {
                field.Builder = null;
            }
        }

        para.Markdown = builder.Render();
        para.Text = builder.PlainText();
        para.Code = para.Shaded && builder.AllCode;
        if (pPr?.Element(W + "sectPr") != null)
        {
            _section++;
            para.SectionBreak = _section < _sectionTypes.Count ? _sectionTypes[_section] : "nextPage";
        }

        _model.Paragraphs.Add(para);
        return para;
    }

    /// <summary>一条边框写成 borders 参数里的值：宽度[:线型][:#颜色]，去掉的边是 none。</summary>
    private static string BorderText(XElement side)
    {
        var val = side.Val() ?? "single";
        if (val is "nil" or "none")
        {
            return "none";
        }

        var width = int.TryParse(side.Val("sz"), out var eighths) ? eighths / 8.0 : 0.5;
        var text = width.ToString("0.##", CultureInfo.InvariantCulture);
        if (val != "single")
        {
            text += ":" + val;
        }

        if (side.Val("color") is { } color && color != "auto" && color != "000000")
        {
            text += ":#" + color;
        }

        return text;
    }

    /// <summary>段落直接格式写成 insert_content 认得的属性；列表段落的缩进由列表决定，不写。</summary>
    private string? Layout(XElement? pPr, bool list, string? styleId)
    {
        if (pPr == null)
        {
            return null;
        }

        var attrs = new List<string>();
        var ind = list ? null : pPr.Element(W + "ind");
        Length("indent", ind?.Val("left") ?? ind?.Val("start"), ind?.Val("leftChars") ?? ind?.Val("startChars"), "leftChars");
        Length("right", ind?.Val("right") ?? ind?.Val("end"), ind?.Val("rightChars") ?? ind?.Val("endChars"), "rightChars");
        Length("firstline", ind?.Val("firstLine"), ind?.Val("firstLineChars"), "firstLineChars");
        Length("hanging", ind?.Val("hanging"), ind?.Val("hangingChars"), "hangingChars");

        var spacing = pPr.Element(W + "spacing");
        Length("before", spacing?.Val("before"), null);
        Length("after", spacing?.Val("after"), null);
        if (spacing?.Val("line") is { } line && int.TryParse(line, out var value))
        {
            var rule = spacing.Val("lineRule");
            attrs.Add("line=" + (rule is null or "auto"
                ? (value / 240.0).ToString("0.##", CultureInfo.InvariantCulture)
                : (rule == "atLeast" ? ">=" : "") + Points(value)));
        }

        if (pPr.Element(W + "tabs") is { } tabs && tabs.Elements(W + "tab").Any(t => t.Val() != "clear"))
        {
            attrs.Add("tabs=" + string.Join(',', tabs.Elements(W + "tab").Where(t => t.Val() != "clear").Select(t =>
            {
                var position = int.TryParse(t.Val("pos"), out var pos) ? (pos / 20.0).ToString("0.#", CultureInfo.InvariantCulture) + "pt" : "0";
                var align = t.Val() switch { "start" => "left", "end" => "right", var other => other };
                var leader = t.Val("leader") switch { "dot" => ":dots", "hyphen" => ":dashes", "underscore" => ":line", "middleDot" => ":middledot", _ => "" };
                return $"{align}:{position}{leader}";
            })));
        }

        if (pPr.Element(W + "pBdr") is { } pBdr && pBdr.HasElements)
        {
            attrs.Add("borders=" + string.Join(',', pBdr.Elements().Select(side =>
                $"{(side.Name.LocalName == "between" ? "insideH" : side.Name.LocalName)}:{BorderText(side)}")));
        }

        if (pPr.Element(W + "shd").Val("fill") is { } fill && fill != "auto" && fill != "FFFFFF")
        {
            attrs.Add("bg=#" + fill);
        }

        foreach (var (element, name) in new[] { ("keepNext", "keepnext"), ("keepLines", "keeplines"), ("pageBreakBefore", "pagebreak") })
        {
            if (pPr.Element(W + element) is { } flag && flag.Val() is null or "1" or "true" or "on")
            {
                attrs.Add(name);
            }
        }

        return attrs.Count > 0 ? string.Join(' ', attrs) : null;

        // 按字符的值（中文首行缩进 2 字符）优先，Word 也是这样处理的；0 不写
        // styleChars：样式链上有这种按字符的缩进、段落上却只有磅值时，那是 Word 导出时折算出来的，不是直接格式
        void Length(string name, string? twips, string? chars, string? styleChars = null)
        {
            if (styleChars != null && _styles.CharIndent(styleId, styleChars))
            {
                if (chars == null && twips != null)
                {
                    return;
                }

                // 显式写成 0 是为了盖住样式里的字符缩进，要读出来，写回时才不会又缩进
                if (chars == "0" && twips is null or "0")
                {
                    attrs.Add($"{name}=0");
                    return;
                }
            }

            if (chars != null && int.TryParse(chars, out var hundredths) && hundredths != 0)
            {
                attrs.Add($"{name}={(hundredths / 100.0).ToString("0.##", CultureInfo.InvariantCulture)}ch");
            }
            else if (twips != null && int.TryParse(twips, out var tw) && tw != 0)
            {
                attrs.Add($"{name}={Points(tw)}");
            }
        }

        static string Points(int twips) => (twips / 20.0).ToString("0.#", CultureInfo.InvariantCulture) + "pt";
    }

    private void ReadInline(XElement element, InlineBuilder builder, Fmt fmt, int paragraph)
    {
        var name = element.Name;
        if (name == W + "r")
        {
            ReadRun(element, builder, fmt, paragraph);
        }
        else if (name == W + "hyperlink")
        {
            var target = element.Attribute(Ns.R + "id")?.Value is { } id && _package.RelationshipById(_part, id) is { } rel
                ? rel.Target
                : element.Val("anchor") is { } anchor ? "#" + anchor : null;
            builder.BeginLink(target);
            foreach (var child in element.Elements())
            {
                ReadInline(child, builder, fmt, paragraph);
            }

            builder.EndLink();
        }
        else if (name == W + "ins" || name == W + "moveTo")
        {
            foreach (var child in element.Elements())
            {
                ReadInline(child, builder, fmt with { Inserted = true }, paragraph);
            }
        }
        else if (name == W + "del" || name == W + "moveFrom")
        {
            foreach (var child in element.Elements())
            {
                ReadInline(child, builder, fmt with { Deleted = true }, paragraph);
            }
        }
        else if (name == W + "fldSimple")
        {
            var field = new FieldState { Paragraph = paragraph, InResult = true, ResultStart = builder.Count, Builder = builder };
            field.Code.Append(element.Val("instr"));
            _fields.Push(field);
            foreach (var child in element.Elements())
            {
                ReadInline(child, builder, fmt, paragraph);
            }

            EndField(builder, paragraph);
        }
        else if (name == W + "sdt" || name == W + "smartTag" || name == W + "customXml")
        {
            var content = name == W + "sdt" ? element.Element(W + "sdtContent") : element;
            foreach (var child in content?.Elements() ?? [])
            {
                ReadInline(child, builder, fmt, paragraph);
            }
        }
        else if (name == W + "bookmarkStart")
        {
            if (element.Val("name") is { } bookmark && !bookmark.StartsWith('_'))
            {
                builder.Raw($"[[#{bookmark}]]", $"");
            }
        }
        else if (name == Ns.M + "oMathPara" || name == Ns.M + "oMath")
        {
            Equation(element, builder, paragraph);
        }
        else if (name == Ns.Mc + "AlternateContent")
        {
            if (element.Element(Ns.Mc + "Choice") is { } choice)
            {
                foreach (var child in choice.Elements())
                {
                    ReadInline(child, builder, fmt, paragraph);
                }
            }
        }
    }

    private void Equation(XElement element, InlineBuilder builder, int paragraph)
    {
        var display = element.Name == Ns.M + "oMathPara";
        var maths = display ? element.Elements(Ns.M + "oMath").ToList() : [element];
        foreach (var _ in maths)
        {
            Count("equation", paragraph, inline: false);
        }

        var (latex, number) = display ? OmmlToLatex.ConvertNumbered(element) : (OmmlToLatex.Convert(element), null);
        builder.Raw(display ? $"$${latex}$${(number != null ? " " + number : "")}" : $"${latex}$", latex);
    }

    private bool InFieldCode => _fields.Count > 0 && !_fields.Peek().InResult;

    private void ReadRun(XElement r, InlineBuilder builder, Fmt inherited, int paragraph)
    {
        var fmt = ReadFormat(r.Element(W + "rPr"), inherited);
        foreach (var child in r.Elements())
        {
            var name = child.Name.LocalName;
            if (child.Name.Namespace == Ns.Mc && name == "AlternateContent")
            {
                if (child.Element(Ns.Mc + "Choice") is { } choice)
                {
                    foreach (var inner in choice.Elements())
                    {
                        RunChild(inner, builder, fmt, paragraph);
                    }
                }

                continue;
            }

            RunChild(child, builder, fmt, paragraph);
        }
    }

    private void RunChild(XElement child, InlineBuilder builder, Fmt fmt, int paragraph)
    {
        if (child.Name.Namespace != W)
        {
            return;
        }

        switch (child.Name.LocalName)
        {
            case "fldChar":
                switch (child.Val("fldCharType"))
                {
                    case "begin":
                        _fields.Push(new FieldState { Paragraph = paragraph, Builder = builder });
                        break;
                    case "separate" when _fields.Count > 0:
                        var current = _fields.Peek();
                        current.InResult = true;
                        current.Paragraph = paragraph;
                        current.ResultStart = builder.Count;
                        current.Builder = builder;
                        break;
                    case "end" when _fields.Count > 0:
                        EndField(builder, paragraph);
                        break;
                }

                return;
            case "instrText" or "delInstrText":
                if (_fields.Count > 0 && !_fields.Peek().InResult)
                {
                    _fields.Peek().Code.Append(child.Value);
                }

                return;
        }

        if (InFieldCode)
        {
            return;
        }

        switch (child.Name.LocalName)
        {
            case "t" or "delText":
                builder.Text(child.Value, fmt);
                break;
            case "tab" or "ptab":
                builder.Text("\t", fmt);
                break;
            case "br":
                switch (child.Val("type"))
                {
                    case "page":
                        builder.Raw("[[pagebreak]]", "\f");
                        break;
                    case "column":
                        builder.Raw("[[columnbreak]]", "\f");
                        break;
                    default:
                        builder.Raw("<br>", "\n");
                        break;
                }

                break;
            case "cr":
                builder.Raw("<br>", "\n");
                break;
            case "noBreakHyphen":
                builder.Text("‑", fmt);
                break;
            case "sym":
                if (int.TryParse(child.Val("char"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var code))
                {
                    // 符号字体（Wingdings 等）的私有区码位 F0xx，近似成同号的普通字符
                    builder.Text(((char)(code >= 0xF000 ? code - 0xF000 : code)).ToString(), fmt);
                }

                break;
            case "footnoteReference":
                Note(builder, child.Val("id"), _footnotes, "^[{0}]");
                break;
            case "endnoteReference":
                Note(builder, child.Val("id"), _endnotes, "[[endnote: {0}]]");
                break;
            case "commentReference":
                Comment(builder, child.Val("id"));
                break;
            case "drawing":
                Drawing(child, builder, paragraph);
                break;
            case "pict":
                Vml(child, builder, paragraph);
                break;
            case "object":
                var inline = ++_inline;
                var progId = child.Descendants().FirstOrDefault(e => e.Name.LocalName == "OLEObject")?.Attribute("ProgID")?.Value;
                var number = Count("ole", paragraph, inline: true);
                _model.Objects.Add(new ObjectInfo { Kind = "ole", Inline = inline, Number = number, Paragraph = paragraph, Detail = progId });
                builder.Raw($"[[object {inline}{(progId != null ? $": {progId}" : "")}]]", "\u0001");
                break;
            case "ruby":
                builder.Text(string.Concat(child.Element(W + "rubyBase")?.Descendants(W + "t").Select(t => t.Value) ?? []), fmt);
                break;
        }
    }

    private void EndField(InlineBuilder builder, int paragraph)
    {
        var field = _fields.Pop();
        var code = field.Code.ToString().Trim();
        if (_fields.Count > 0 || field.Builder != builder || field.Paragraph != paragraph)
        {
            return;
        }

        // 域结果只在本段之内：整个替换成一个标记。超链接域显示成链接
        var start = field.ResultStart >= 0 ? field.ResultStart : builder.Count;
        var parts = code.Split(' ', 2, StringSplitOptions.RemoveEmptyEntries);
        var keyword = parts.Length > 0 ? parts[0].ToUpperInvariant() : "";
        if (keyword == "HYPERLINK" && parts.Length > 1)
        {
            var url = HyperlinkTarget(parts[1]);
            builder.WrapLink(start, url);
            return;
        }

        builder.WrapField(start, code);
    }

    private static string HyperlinkTarget(string arguments)
    {
        var text = arguments.Trim();
        var anchor = text.StartsWith(@"\l", StringComparison.Ordinal);
        if (anchor)
        {
            text = text[2..].Trim();
        }

        var quoted = text.StartsWith('"') && text.IndexOf('"', 1) is var end and > 0 ? text[1..end] : text.Split(' ')[0];
        return anchor ? "#" + quoted : quoted;
    }

    private void Note(InlineBuilder builder, string? id, Dictionary<string, string> notes, string format)
    {
        var text = id != null && notes.TryGetValue(id, out var note) ? note : "…";
        builder.Raw(string.Format(CultureInfo.InvariantCulture, format, text), "");
    }

    private void Comment(InlineBuilder builder, string? id)
    {
        if (id == null)
        {
            return;
        }

        if (!_commentOrder.TryGetValue(id, out var order))
        {
            order = _commentOrder[id] = _commentOrder.Count + 1;
        }

        var text = _comments.TryGetValue(id, out var comment)
            ? $": {Truncate(comment.Text, 80)}{(comment.Author != null ? $" — {comment.Author}" : "")}"
            : "";
        builder.Raw($"[[comment {order}{text}]]", "");
    }

    private int Count(string kind, int paragraph, bool inline)
    {
        _kindCounts[kind] = _kindCounts.GetValueOrDefault(kind) + 1;
        if (kind == "equation")
        {
            _model.Objects.Add(new ObjectInfo { Kind = kind, Number = _kindCounts[kind], Paragraph = paragraph });
        }

        return _kindCounts[kind];
    }

    private void Drawing(XElement drawing, InlineBuilder builder, int paragraph)
    {
        var container = drawing.Element(Ns.Wp + "inline") ?? drawing.Element(Ns.Wp + "anchor");
        if (container == null)
        {
            return;
        }

        var floating = container.Name == Ns.Wp + "anchor";
        var extent = container.Element(Ns.Wp + "extent");
        double? width = double.TryParse((string?)extent?.Attribute("cx"), out var cx) ? Math.Round(cx / 12700, 1) : null;
        double? height = double.TryParse((string?)extent?.Attribute("cy"), out var cy) ? Math.Round(cy / 12700, 1) : null;
        var docPr = container.Element(Ns.Wp + "docPr");
        var name = (string?)docPr?.Attribute("name");
        var description = (string?)docPr?.Attribute("descr") ?? (string?)docPr?.Attribute("title");
        var data = container.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData");
        var uri = (string?)data?.Attribute("uri") ?? "";

        var (kind, detail) = uri switch
        {
            "http://schemas.openxmlformats.org/drawingml/2006/picture" => ("image", null),
            "http://schemas.openxmlformats.org/drawingml/2006/chart" => ("chart", ChartSummary(data!)),
            "http://schemas.microsoft.com/office/drawing/2014/chartex" => ("chart", ChartexSummary(data!)),
            "http://schemas.openxmlformats.org/drawingml/2006/diagram" => ("smartart", null),
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape" => ShapeSummary(data!),
            "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" => ("group", null),
            "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" => ("canvas", null),
            _ => ("object", null),
        };

        // 新式图表不在 InlineShapes 里
        var modern = uri == "http://schemas.microsoft.com/office/drawing/2014/chartex";
        int? inline = floating || modern ? null : ++_inline;
        var number = Count(kind, paragraph, !floating);
        _model.Objects.Add(new ObjectInfo
        {
            Kind = kind, Inline = inline, Number = number, Name = name, Description = description, Paragraph = paragraph,
            Width = width, Height = height, Floating = floating, Detail = detail, Modern = modern,
        });

        var label = new StringBuilder($"[[{kind} ");
        label.Append(floating && kind is not ("image" or "chart") ? $"\"{name}\"" : number.ToString(CultureInfo.InvariantCulture));
        var info = new List<string>();
        if (floating)
        {
            info.Add("floating");
        }

        if (width != null && height != null)
        {
            info.Add($"{width}×{height}pt");
        }

        if (!string.IsNullOrWhiteSpace(description))
        {
            info.Add($"\"{Truncate(description, 60)}\"");
        }

        if (detail != null)
        {
            info.Add(detail);
        }

        if (info.Count > 0)
        {
            label.Append(": ").Append(string.Join(", ", info));
        }

        label.Append("]]");
        builder.Raw(label.ToString(), floating ? "" : "\u0001");
    }

    private (string Kind, string? Detail) ShapeSummary(XElement data)
    {
        var text = string.Join(" / ", data.Descendants(W + "txbxContent").Elements(W + "p")
            .Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value)))
            .Where(t => t.Length > 0));
        var geometry = (string?)data.Descendants(Ns.A + "prstGeom").FirstOrDefault()?.Attribute("prst");
        return text.Length > 0 ? ("textbox", $"text \"{Truncate(text, 80)}\"") : ("shape", geometry);
    }

    private void Vml(XElement pict, InlineBuilder builder, int paragraph)
    {
        var shape = pict.Elements().FirstOrDefault();
        if (shape == null)
        {
            return;
        }

        var style = (string?)shape.Attribute("style") ?? "";
        var floating = style.Contains("position:absolute", StringComparison.OrdinalIgnoreCase);
        var text = string.Join(" / ", pict.Descendants(W + "txbxContent").Elements(W + "p")
            .Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value))).Where(t => t.Length > 0));
        var kind = shape.Descendants(Ns.V + "imagedata").Any() ? "image" : text.Length > 0 ? "textbox" : "shape";
        int? inline = floating ? null : ++_inline;
        var number = Count(kind, paragraph, !floating);
        var name = (string?)shape.Attribute("alt") ?? (string?)shape.Attribute("id");
        _model.Objects.Add(new ObjectInfo { Kind = kind, Inline = inline, Number = number, Name = name, Paragraph = paragraph, Floating = floating });
        var label = floating ? $"\"{name}\"" : number.ToString(CultureInfo.InvariantCulture);
        builder.Raw($"[[{kind} {label}{(floating ? ": floating" : "")}{(text.Length > 0 ? $", text \"{Truncate(text, 80)}\"" : "")}]]", floating ? "" : "\u0001");
    }

    private string? ChartSummary(XElement data)
    {
        var id = data.Element(Ns.C + "chart")?.Attribute(Ns.R + "id")?.Value;
        if (id == null || _package.RelationshipById(_part, id) is not { } rel || _package.Xml(rel.Target)?.Root is not { } space)
        {
            return null;
        }

        var chart = space.Element(Ns.C + "chart");
        var plot = chart?.Element(Ns.C + "plotArea");
        var types = plot?.Elements().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal))
            .Select(e => e.Name.LocalName == "barChart" && e.Element(Ns.C + "barDir")?.Attribute("val")?.Value is null or "col"
                ? "column"
                : e.Name.LocalName[..^5]).Distinct().ToList() ?? [];
        var series = plot?.Descendants(Ns.C + "ser").Count() ?? 0;
        var first = plot?.Descendants(Ns.C + "ser").FirstOrDefault();
        var points = (first?.Element(Ns.C + "val") ?? first?.Element(Ns.C + "yVal"))?.Descendants(Ns.C + "ptCount").FirstOrDefault()?.Attribute("val")?.Value;
        var title = chart?.Element(Ns.C + "title") is { } t ? string.Concat(t.Descendants(Ns.A + "t").Select(x => x.Value)) : null;
        var parts = new List<string> { string.Join("+", types) };
        if (!string.IsNullOrEmpty(title))
        {
            parts.Add($"title \"{title}\"");
        }

        parts.Add($"{series} series × {points ?? "?"} points");
        return string.Join(", ", parts);
    }

    private string? ChartexSummary(XElement data)
    {
        var id = data.Descendants().FirstOrDefault(e => e.Attribute(Ns.R + "id") != null)?.Attribute(Ns.R + "id")?.Value;
        if (id == null || _package.RelationshipById(_part, id) is not { } rel || _package.Xml(rel.Target)?.Root is not { } space)
        {
            return null;
        }

        var layout = space.Descendants(Ns.Cx + "series").FirstOrDefault()?.Attribute("layoutId")?.Value;
        return layout;
    }

    private Fmt ReadFormat(XElement? rPr, Fmt inherited)
    {
        if (rPr == null)
        {
            return inherited;
        }

        var underline = rPr.Element(W + "u").Val();
        var color = rPr.Element(W + "color").Val();
        var fill = rPr.Element(W + "shd").Val("fill");
        var fonts = rPr.Element(W + "rFonts");
        var ascii = fonts.Val("ascii") ?? fonts.Val("hAnsi");
        var eastAsia = fonts.Val("eastAsia");
        var charStyle = rPr.Element(W + "rStyle").Val();
        return inherited with
        {
            Bold = rPr.Element(W + "b").Toggle() ?? inherited.Bold,
            Italic = rPr.Element(W + "i").Toggle() ?? inherited.Italic,
            Underline = underline == null ? inherited.Underline : underline == "none" ? null : underline,
            Strike = rPr.Element(W + "strike").Toggle() ?? inherited.Strike,
            DoubleStrike = rPr.Element(W + "dstrike").Toggle() ?? inherited.DoubleStrike,
            VertAlign = rPr.Element(W + "vertAlign").Val() is { } va && va != "baseline" ? va : inherited.VertAlign,
            Color = color is null or "auto" ? inherited.Color : "#" + color.ToUpperInvariant(),
            Highlight = rPr.Element(W + "highlight").Val() is { } h && h != "none" ? h : inherited.Highlight,
            Size = double.TryParse(rPr.Element(W + "sz").Val(), CultureInfo.InvariantCulture, out var half) ? half / 2 : inherited.Size,
            Font = ascii ?? inherited.Font,
            EastAsiaFont = eastAsia ?? inherited.EastAsiaFont,
            Shading = fill is null or "auto" ? inherited.Shading : "#" + fill.ToUpperInvariant(),
            Caps = rPr.Element(W + "caps").Toggle() ?? inherited.Caps,
            SmallCaps = rPr.Element(W + "smallCaps").Toggle() ?? inherited.SmallCaps,
            Hidden = rPr.Element(W + "vanish").Toggle() ?? inherited.Hidden,
            CharStyle = charStyle != null ? _styles.DisplayName(charStyle) : inherited.CharStyle,
        };
    }

    private Dictionary<string, string> Notes(string relType, string element)
    {
        var result = new Dictionary<string, string>();
        if (_package.Related(relType) is not { } part || _package.Xml(part)?.Root is not { } root)
        {
            return result;
        }

        foreach (var note in root.Elements(W + element))
        {
            if (note.Attribute(W + "id")?.Value is { } id && note.Val("type") is null or "normal")
            {
                result[id] = string.Join(" ", note.Elements(W + "p").Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value)).Trim()))
                    .Trim();
            }
        }

        return result;
    }

    private Dictionary<string, (string, string?)> Comments()
    {
        var result = new Dictionary<string, (string, string?)>();
        if (_package.Related(Ns.CommentsRel) is not { } part || _package.Xml(part)?.Root is not { } root)
        {
            return result;
        }

        foreach (var comment in root.Elements(W + "comment"))
        {
            if (comment.Attribute(W + "id")?.Value is { } id)
            {
                var text = string.Join(" ", comment.Elements(W + "p").Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value)).Trim()));
                result[id] = (text.Trim(), comment.Attribute(W + "author")?.Value);
            }
        }

        return result;
    }

    public static string Truncate(string text, int max) => text.Length <= max ? text : text[..max] + "…";
}
