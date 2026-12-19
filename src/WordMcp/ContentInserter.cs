using System.Globalization;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using WordMcp.Markdown;
using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>
/// 把 markdown 写进文档：生成 WordprocessingML，一次 InsertXML 插入，再由 COM 补做 Word 才能做的部分（分节符、目录、脚注、公式排版、域更新）。
/// InsertXML 的行为（实测）：在段首插入 → 干净地插在该段之前；整段（含段落标记）替换 → 精确替换，最后一段也行；
/// 在段中插入 → 第一段和光标前的文字合成一段，并多出一个段落标记。段内插入因此在插入后删掉多出的段落标记，合并后的段落保留原段落的格式。
/// </summary>
internal sealed class ContentInserter(Word.Document document)
{
    public sealed record Result(Word.Range Range, int First, int Last, List<string> Notes);

    public Result Insert(string markdown, Target target, string position, string mathFormat = "latex", string? baseDirectory = null)
    {
        // 空白的 markdown 就是要一个空段落（隔开两个表格、留空行），不当成错误
        var blocks = MdParser.Parse(markdown);
        if (blocks.Count == 0)
        {
            blocks = [new MdPara(MdParaKind.Normal, 0, [], MdAttrs.None)];
        }

        return Insert(blocks, target, position, mathFormat, baseDirectory);
    }

    // 新内容以表格开头：插入点紧跟在表格后面时要先垫一个段落，否则两个表格被 Word 并成一个
    private bool _leadingTable;

    // 新内容以表格结尾：插入范围后面紧跟表格时要留一个段落隔开
    private bool _trailingTable;

    // 新内容就是一个空段落：不能拿文末现成的空段落充数
    private bool _blank;

    public Result Insert(List<MdBlock> blocks, Target target, string position, string mathFormat, string? baseDirectory)
    {
        _leadingTable = blocks.Count > 0 && blocks[0] is MdTable;
        _trailingTable = blocks.Count > 0 && blocks[^1] is MdTable;
        _blank = blocks is [MdPara { Kind: MdParaKind.Normal, Content.Count: 0 }];
        var resolver = new StyleResolver(document);
        var (ids, stylesPart) = resolver.Ensure(WordMlWriter.RequiredStyles(blocks));
        var writer = new WordMlWriter(ids, TextWidth(target.Range), baseDirectory);
        var package = writer.Build(blocks, stylesPart).ToXml();

        var inline = blocks is [MdPara { Kind: MdParaKind.Normal, Attrs.IsEmpty: true, Content.Count: > 0 }];
        // at=start 而文档以表格开头：不管 position 是什么都插到表格前面，不能插进第一个单元格
        var inserted = target.Range.End == 0 && AtTableAtDocumentStart(target.Range) ? BlockBefore(target.Range, package) : position.ToLowerInvariant() switch
        {
            "replace" => target.Block ? ReplaceBlock(target.Range, package) : inline ? InlineAt(target.Range, package) : BlockAtPoint(Cut(target.Range), package),
            "before" => target.Block ? BlockBefore(target.Range, package) : At(Collapsed(target.Range, start: true), inline, package),
            "after" => target.Block ? BlockAfter(target.Range, package) : At(Collapsed(target.Range, start: false), inline, package),
            "start" => At(InsideStart(target.Range), inline, package),
            "end" => At(InsideEnd(target.Range), inline, package),
            _ => throw new McpException($"Unknown position '{position}'. Use after, before, replace, start or end."),
        };

        var notes = new List<string>(writer.Notes);
        PostProcess(inserted, writer.Placeholders, mathFormat, notes);
        var (first, last) = Wd.ParagraphSpan(document, inserted);
        Wd.Reveal(inserted);
        return new Result(inserted, first, last, notes);
    }

    /// <summary>用一个现成的包（比如某个对象自己的 WordOpenXML 改过之后）替换段内的一段内容，返回替换后的范围。</summary>
    public Word.Range ReplaceInline(Word.Range range, string package) => InlineAt(range, package);

    /// <summary>用一个现成的包替换整段（含段落标记）。</summary>
    public Word.Range ReplaceParagraphs(Word.Range range, string package) => ReplaceBlock(range, package);

    private Word.Range At(Word.Range point, bool inline, string package) => inline ? InlineAt(point, package) : BlockAtPoint(point, package);

    private static Word.Range Collapsed(Word.Range range, bool start)
    {
        var point = range.Duplicate;
        point.Collapse(start ? Word.WdCollapseDirection.wdCollapseStart : Word.WdCollapseDirection.wdCollapseEnd);
        return point;
    }

    private Word.Range InsideStart(Word.Range range) => document.Range(range.Paragraphs.First.Range.Start, range.Paragraphs.First.Range.Start);

    private Word.Range InsideEnd(Word.Range range)
    {
        // 段落标记（或单元格结束标记）之前
        var end = range.Paragraphs.Last.Range.End - 1;
        return document.Range(end, end);
    }

    private static Word.Range Cut(Word.Range range)
    {
        var start = range.Start;
        range.Delete();
        return range.Document.Range(start, start);
    }

    /// <summary>插入 XML，返回插入后的内容范围（按故事长度的变化推算，页眉页脚等故事也适用）。</summary>
    private Word.Range InsertXml(Word.Range range, string package)
    {
        var story = range.StoryType;
        if (_leadingTable && FollowsTable(range))
        {
            var (from, to) = (range.Start, range.End);
            StoryRangeAt(range, from).InsertBefore("\r");
            range = Story(story, from + 1, to + 1);
        }

        if (_trailingTable && range.End > range.Start && PrecedesTable(range))
        {
            // 在范围最后一个段落标记前再拆出一段：范围照旧替换，原来的段落标记成为两张表之间的空段落
            var (from, to) = (range.Start, range.End);
            StoryRangeAt(range, to - 1).InsertAfter("\r");
            range = Story(story, from, to);
        }

        var start = range.Start;
        var replaced = range.End - range.Start;
        var before = range.StoryLength;
        range.InsertXML(package);
        var after = StoryRange(story, start).StoryLength;
        return Story(story, start, start + replaced + (after - before));
    }

    /// <summary>位置在表格之外，而紧挨着它前面的是表格（行尾标记）。</summary>
    private bool FollowsTable(Word.Range range)
    {
        if (range.Start == 0 || Wd.Try(() => StoryRangeAt(range, range.Start).Information[Word.WdInformation.wdWithInTable]) is not false)
        {
            return false;
        }

        var previous = StoryRangeAt(range, range.Start - 1);
        return Wd.Try(() => previous.Information[Word.WdInformation.wdWithInTable]) is true;
    }

    /// <summary>范围本身不在表格里，紧接在它后面的是表格。</summary>
    private bool PrecedesTable(Word.Range range)
    {
        if (range.End >= range.StoryLength || Wd.Try(() => StoryRangeAt(range, range.End - 1).Information[Word.WdInformation.wdWithInTable]) is not false)
        {
            return false;
        }

        return Wd.Try(() => StoryRangeAt(range, range.End).Information[Word.WdInformation.wdWithInTable]) is true;
    }

    private Word.Range StoryRange(Word.WdStoryType story, int position) =>
        story == Word.WdStoryType.wdMainTextStory ? document.Range(position, position) : StoryOf(story, position);

    private Word.Range Story(Word.WdStoryType story, int start, int end)
    {
        if (story == Word.WdStoryType.wdMainTextStory)
        {
            return document.Range(start, end);
        }

        var range = StoryOf(story, start).Duplicate;
        range.SetRange(start, end);
        return range;
    }

    private Word.Range StoryOf(Word.WdStoryType story, int position)
    {
        // 页眉页脚各节共用一个故事类型，找包含该位置的那个
        foreach (Word.Section section in document.Sections)
        {
            foreach (Word.HeaderFooter hf in Enumerable.Concat(section.Headers.Cast<Word.HeaderFooter>(), section.Footers.Cast<Word.HeaderFooter>()))
            {
                var r = hf.Range;
                if (r.StoryType == story && position >= r.Start && position <= r.End)
                {
                    return r;
                }
            }
        }

        return document.StoryRanges[story];
    }

    /// <summary>段内插入：插入后删掉 XML 多带的段落标记，让新内容和原段落合成一段（合并后的段落保留原段落的格式）。</summary>
    private Word.Range InlineAt(Word.Range point, string package)
    {
        var inserted = InsertXml(point, package);
        var mark = inserted.Duplicate;
        mark.SetRange(inserted.End - 1, inserted.End);
        if (mark.Text == "\r")
        {
            mark.Delete();
            inserted.SetRange(inserted.Start, inserted.End - 1);
        }

        return inserted;
    }

    /// <summary>在段落中间的某一点插入块：段首 → 插在该段前；段尾 → 插在该段后；段中 → 先把段落拆成两段。</summary>
    private Word.Range BlockAtPoint(Word.Range point, string package)
    {
        var paragraph = point.Paragraphs.First.Range;
        if (point.Start <= paragraph.Start)
        {
            return InsertXml(point, package);
        }

        if (point.Start >= paragraph.End - 1)
        {
            return BlockAfter(paragraph, package);
        }

        var split = point.Duplicate;
        split.InsertAfter("\r");
        var start = split.End;
        return InsertXml(StoryRangeAt(point, start), package);
    }

    private Word.Range StoryRangeAt(Word.Range sample, int position)
    {
        var range = sample.Duplicate;
        range.SetRange(position, position);
        return range;
    }

    private Word.Range BlockBefore(Word.Range target, string package)
    {
        // 文档开头就是表格：在表格前面加一个空段落再替换它
        if (AtTableAtDocumentStart(target))
        {
            ParagraphBeforeFirstTable();
            var empty = document.Paragraphs[1].Range;
            return InsertXml(empty, package);
        }

        // 目标是表格：插到表格前一段之后
        if (Wd.Try(() => target.Information[Word.WdInformation.wdWithInTable]) is true && target.Tables.Count > 0 &&
            target.Start == target.Tables[1].Range.Start && target.Start > 0)
        {
            var previous = document.Range(target.Start - 1, target.Start - 1).Paragraphs.First.Range;
            if (Wd.Try(() => previous.Information[Word.WdInformation.wdWithInTable]) is not true)
            {
                return BlockAfter(previous, package);
            }
        }

        return InsertXml(StoryRangeAt(target, target.Start), package);
    }

    private bool AtTableAtDocumentStart(Word.Range target) =>
        target.Start == 0 && target.StoryType == Word.WdStoryType.wdMainTextStory &&
        Wd.Try(() => target.Information[Word.WdInformation.wdWithInTable]) is true && document.Tables.Count > 0;

    /// <summary>
    /// 在文档开头的表格前面空出一个段落。Table.Split(1) 遇到有竖向合并单元格的表格会报错（"对象已被删除"），
    /// 这时改用窗口选区的"拆分表格"，效果相同。
    /// </summary>
    private void ParagraphBeforeFirstTable()
    {
        var table = document.Tables[1];
        try
        {
            table.Split(1);
            return;
        }
        catch (Exception e) when (e is COMException or ArgumentException)
        {
        }

        document.Range(0, 0).Select();
        document.ActiveWindow.Selection.SplitTable();
        if (Wd.Try(() => document.Paragraphs[1].Range.Information[Word.WdInformation.wdWithInTable]) is not false)
        {
            throw new McpException("Could not make room above the table at the start of the document.");
        }
    }

    private Word.Range BlockAfter(Word.Range target, string package)
    {
        // 目标是表格：表格后面一定跟着一个段落，插到那一段之前
        if (target.Tables.Count > 0 && target.End == target.Tables[1].Range.End && Wd.Try(() => target.Tables[1].NestingLevel) == 1)
        {
            return InsertXml(StoryRangeAt(target, target.End), package);
        }

        var last = target.Paragraphs.Last.Range;

        // 文末的空段落（比如新建的空白文档）直接用掉
        if (!_blank && last.End >= document.Content.End && last.StoryType == Word.WdStoryType.wdMainTextStory && last.Text == "\r" && IsEndOfDocumentTarget(target))
        {
            return InsertXml(last, package);
        }

        // InsertParagraphAfter 之后 last 会扩到新段落，所以按原来的结束位置找新加的空段落。
        // 紧跟着表格的段落用 InsertParagraphAfter 会把新段落加进表格第一个单元格，改为在它的段落标记前拆出一段
        var end = last.End;
        if (PrecedesTable(last))
        {
            StoryRangeAt(last, end - 1).InsertAfter("\r");
        }
        else
        {
            last.InsertParagraphAfter();
        }

        var added = StoryRangeAt(target, end).Paragraphs.First.Range;
        return DropParagraphAfterTable(InsertXml(added, package));
    }

    /// <summary>
    /// 以表格结尾的内容替换一个段落后，Word 会在表格后面补一个空段落（表格后必须有段落标记）。
    /// 表格后面本来就还有正文段落时，这个空段落是多余的，删掉。
    /// </summary>
    private Word.Range DropParagraphAfterTable(Word.Range inserted)
    {
        var last = inserted.Paragraphs.Last.Range;
        if (last.Text != "\r" || last.End != inserted.End || last.Start == inserted.Start ||
            Wd.Try(() => last.Information[Word.WdInformation.wdWithInTable]) is true)
        {
            return inserted;
        }

        var before = StoryRangeAt(inserted, last.Start - 1);
        var next = Wd.Try(() => last.Next(Word.WdUnits.wdParagraph, 1));
        if (Wd.Try(() => before.Information[Word.WdInformation.wdWithInTable]) is not true || next == null ||
            Wd.Try(() => next.Information[Word.WdInformation.wdWithInTable]) is true)
        {
            return inserted;
        }

        var start = last.Start;
        last.Delete();
        inserted.SetRange(inserted.Start, start);
        return inserted;
    }

    private bool IsEndOfDocumentTarget(Word.Range target) => target.Start == target.End && target.End >= document.Content.End - 1;

    /// <summary>整段替换。最后一段是分节符时保留它（只替换到分节符之前），免得把后面一节的版式并掉。</summary>
    private Word.Range ReplaceBlock(Word.Range target, string package)
    {
        var range = target.Duplicate;
        var lastChar = range.Duplicate;
        lastChar.SetRange(range.End - 1, range.End);
        if (lastChar.Text == "\f" && range.End - range.Start > 1)
        {
            range.SetRange(range.Start, range.End - 1);
        }

        return DropParagraphAfterTable(InsertXml(range, package));
    }

    internal static double TextWidth(Word.Range range)
    {
        try
        {
            if (Wd.Try(() => range.Information[Word.WdInformation.wdWithInTable]) is true && range.Cells.Count > 0)
            {
                var cell = range.Cells[1];
                return Math.Max(36, cell.Width - cell.LeftPadding - cell.RightPadding);
            }

            var setup = range.Sections[1].PageSetup;
            var width = setup.PageWidth - setup.LeftMargin - setup.RightMargin - setup.Gutter;
            var columns = setup.TextColumns;
            if (columns.Count > 1)
            {
                width = columns[1].Width;
            }

            return width > 36 ? width : 451;
        }
        catch (COMException)
        {
            return 451;
        }
    }

    // ---------------- 插入后的补做 ----------------

    private void PostProcess(Word.Range inserted, List<Placeholder> placeholders, string mathFormat, List<string> notes)
    {
        var hasFields = false;
        var numbered = new List<(Word.Range At, string Number)>();
        foreach (var placeholder in placeholders)
        {
            if (!document.Bookmarks.Exists(placeholder.Bookmark))
            {
                notes.Add($"Lost the position of a {placeholder.Kind}; it was not inserted.");
                continue;
            }

            var bookmark = document.Bookmarks[placeholder.Bookmark];
            var at = bookmark.Range;
            bookmark.Delete();
            switch (placeholder.Kind)
            {
                case "eqnumber":
                    numbered.Add((at, placeholder.Argument));
                    break;
                case "section":
                    SectionBreak(at, placeholder.Argument);
                    break;
                case "toc":
                    Toc(at, placeholder.Argument);
                    break;
                case "footnote" or "endnote":
                    var text = MdPlain.Text(placeholder.Content ?? []);
                    if (placeholder.Kind == "footnote")
                    {
                        document.Footnotes.Add(at, Text: text);
                    }
                    else
                    {
                        document.Endnotes.Add(at, Text: text);
                    }

                    break;
                case "image":
                    Picture(at, placeholder.Argument, placeholder.Attrs ?? MdAttrs.None);
                    break;
            }
        }

        if (Wd.Try(() => inserted.OMaths.Count) is > 0)
        {
            BuildEquations(inserted, mathFormat, notes);
        }

        // 从后往前加编号：替换段落不会挪动前面公式的位置
        foreach (var (at, number) in numbered.OrderByDescending(n => n.At.Start))
        {
            NumberEquation(at, number);
        }

        hasFields = Wd.Try(() => inserted.Fields.Count) is > 0;
        if (hasFields)
        {
            inserted.Fields.Update();
        }
    }

    private void SectionBreak(Word.Range at, string kind)
    {
        var type = kind.ToLowerInvariant() switch
        {
            "continuous" => Word.WdBreakType.wdSectionBreakContinuous,
            "evenpage" or "even" => Word.WdBreakType.wdSectionBreakEvenPage,
            "oddpage" or "odd" => Word.WdBreakType.wdSectionBreakOddPage,
            _ => Word.WdBreakType.wdSectionBreakNextPage,
        };

        // 占位的是一个空段落：在它前面插入分节符（分节符本身就结束一段），再删掉这个空段落，免得新的一节以空行开头。
        // 后面紧跟表格或已是文末时留着它（表格前、文末都必须有段落）
        var paragraph = at.Paragraphs.First.Range;
        var start = paragraph.Start;
        StoryRangeAt(paragraph, start).InsertBreak(type);
        var empty = StoryRangeAt(paragraph, start + 1).Paragraphs.First.Range;
        if (empty.Text == "\r" && Wd.Try(() => empty.Next(Word.WdUnits.wdParagraph, 1)) is { } next &&
            Wd.Try(() => next.Information[Word.WdInformation.wdWithInTable]) is not true)
        {
            empty.Delete();
        }
    }

    private void Toc(Word.Range at, string levels)
    {
        var bits = levels.Split('-', StringSplitOptions.TrimEntries);
        var upper = bits.Length > 0 && int.TryParse(bits[0], out var u) ? u : 1;
        var lower = bits.Length > 1 && int.TryParse(bits[1], out var l) ? l : bits.Length == 1 && upper > 1 ? upper : 3;
        if (bits.Length == 1)
        {
            (upper, lower) = (1, upper);
        }

        var point = at.Paragraphs.First.Range;
        point.Collapse(Word.WdCollapseDirection.wdCollapseStart);
        document.TablesOfContents.Add(point, UseHeadingStyles: true, UpperHeadingLevel: upper, LowerHeadingLevel: lower,
            UseHyperlinks: true, IncludePageNumbers: true, RightAlignPageNumbers: true, HidePageNumbersInWeb: true);
    }

    private void Picture(Word.Range at, string path, MdAttrs attrs)
    {
        var shape = document.InlineShapes.AddPicture(path, LinkToFile: false, SaveWithDocument: true, Range: at);
        var (width, height) = WordMlWriter.ImageSize(shape.Width, shape.Height, attrs, TextWidth(at));
        shape.LockAspectRatio = MsoTriState.msoFalse;
        shape.Width = (float)width;
        shape.Height = (float)height;
        shape.LockAspectRatio = MsoTriState.msoTrue;
    }

    /// <summary>
    /// 给独立公式加编号：把公式内容包进公式数组（m:eqArr，maxDist），末尾接 "#" 和编号。
    /// 这是 Word 自己的编号结构（在公式里输入 E=mc^2#(1) 回车得到的就是它）：公式居中、编号排到右边，公式仍按独立公式排版。
    /// </summary>
    private void NumberEquation(Word.Range at, string number)
    {
        var paragraph = at.Paragraphs[1].Range;
        var package = FlatOpc.Parse(paragraph.WordOpenXML);
        var math = package.Xml(FlatOpc.DocumentPart)?.Descendants(Ns.M + "oMath").FirstOrDefault();
        if (math == null)
        {
            return;
        }

        XElement Run(string text) => new(Ns.M + "r", new XElement(Ns.M + "t", text));
        var inner = number.Trim();
        var label = inner.Length >= 2 && inner[0] is '(' or '（' && inner[^1] is ')' or '）'
            ? new XElement(Ns.M + "d", new XElement(Ns.M + "e", Run(inner[1..^1])))
            : Run(inner);
        var content = math.Nodes().ToList();
        math.RemoveNodes();
        math.Add(new XElement(Ns.M + "eqArr",
            new XElement(Ns.M + "eqArrPr", new XElement(Ns.M + "maxDist", new XAttribute(Ns.M + "val", "1"))),
            new XElement(Ns.M + "e", content, Run("#"), label)));
        ReplaceBlock(paragraph, package.ToXml());
    }

    /// <summary>
    /// 公式以线性文本插入，再逐个 BuildUp 成二维排版。BuildUp 按 Word 当前的公式输入格式解析，
    /// 所以临时切到所需格式（LaTeX 或 UnicodeMath），完成后恢复用户原来的设置。
    /// </summary>
    private static void BuildEquations(Word.Range inserted, string format, List<string> notes)
    {
        var app = inserted.Application;
        var wantLatex = !format.Equals("unicode", StringComparison.OrdinalIgnoreCase) && !format.Equals("unicodemath", StringComparison.OrdinalIgnoreCase);
        var latexOn = Wd.Try(() => app.CommandBars.GetPressedMso("EquationLaTexFormat"));
        var switched = false;
        if (latexOn != wantLatex)
        {
            switched = Wd.Try(() =>
            {
                app.CommandBars.ExecuteMso(wantLatex ? "EquationLaTexFormat" : "EquationUnicodeFormat");
                return true;
            });
            if (!switched && wantLatex)
            {
                notes.Add("Could not switch Word's equation input to LaTeX; equations were built with the current format.");
            }
        }

        try
        {
            var maths = inserted.OMaths;
            for (var i = maths.Count; i >= 1; i--)
            {
                var math = maths[i];
                if (Wd.Try(() =>
                    {
                        math.BuildUp();
                        return true;
                    }) != true)
                {
                    notes.Add($"Equation \"{Wd.Truncate(math.Range.Text, 60)}\" could not be built up; check its syntax.");
                }
            }
        }
        finally
        {
            if (switched)
            {
                Wd.Try(() =>
                {
                    app.CommandBars.ExecuteMso(wantLatex ? "EquationUnicodeFormat" : "EquationLaTexFormat");
                    return true;
                });
            }
        }
    }
}
