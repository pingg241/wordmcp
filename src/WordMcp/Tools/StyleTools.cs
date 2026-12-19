using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Server;
using WordMcp.OpenXml;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class StyleTools(WordSession word)
{
    [McpServerTool(Name = "list_styles", ReadOnly = true)]
    [Description("List the document's styles with their effective font and paragraph settings. By default only styles in use; all=true lists every defined style.")]
    public Task<string> ListStyles(
        [Description("paragraph | character | table | all")] string type = "all",
        [Description("Include styles that are defined but not used.")] bool all = false,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var package = FlatOpc.Parse(d.Content.WordOpenXML);
            var sheet = new StyleSheet(package.Related(Ns.StylesRel) is { } part ? package.Xml(part) : null);
            var used = new HashSet<string>(StringComparer.Ordinal);
            foreach (var element in package.Xml(FlatOpc.DocumentPart)?.Descendants() ?? [])
            {
                if (element.Name == Ns.W + "pStyle" || element.Name == Ns.W + "rStyle" || element.Name == Ns.W + "tblStyle")
                {
                    used.Add(element.Val() ?? "");
                }
                else if (element.Name == Ns.W + "p" && element.Element(Ns.W + "pPr")?.Element(Ns.W + "pStyle") == null &&
                         sheet.Default("paragraph") is { } normal)
                {
                    // 没写 pStyle 的段落用的是默认段落样式（正文）
                    used.Add(normal.Id);
                }
            }

            var resolver = new StyleResolver(d);
            var text = new StringBuilder();
            foreach (var group in sheet.All.Where(s => type == "all" || s.Type == type)
                         .Where(s => all || used.Contains(s.Id) || s.IsDefault && s.Type == "paragraph")
                         .GroupBy(s => s.Type).OrderBy(g => g.Key switch { "paragraph" => 0, "character" => 1, "table" => 2, _ => 3 }))
            {
                text.AppendLine($"{char.ToUpperInvariant(group.Key[0])}{group.Key[1..]} styles:");
                foreach (var info in group.OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase))
                {
                    var name = StyleSheet.Display(info.Name);
                    var style = Wd.Try(() => resolver.Lookup(info.Name, info.Type));
                    var local = Wd.Try(() => style?.NameLocal);
                    text.Append("  ").Append(name);
                    if (local != null && !local.Equals(name, StringComparison.OrdinalIgnoreCase))
                    {
                        text.Append($" ({local})");
                    }

                    if (style != null && info.Type != "table")
                    {
                        text.Append(": ").Append(Describe(resolver, style, info.Type == "paragraph"));
                    }

                    text.AppendLine(used.Contains(info.Id) ? "" : "  [unused]");
                }
            }

            return text.ToString().TrimEnd();
        }, cancellationToken);

    /// <summary>改段落样式时提醒：基于它的样式（以及用它的表格、页眉页脚）也跟着变，模型常以为只改了这一个。</summary>
    private static string Followers(Word.Document d, StyleResolver resolver, Word.Style style)
    {
        if (Wd.Try(() => style.Type) != Word.WdStyleType.wdStyleTypeParagraph ||
            Wd.Try(() => FlatOpc.Parse(d.Range(0, 0).WordOpenXML)) is not { } package ||
            package.Related(Ns.StylesRel) is not { } part)
        {
            return "";
        }

        var sheet = new StyleSheet(package.Xml(part));
        var name = Wd.Try(() => style.BuiltIn) == true ? resolver.EnglishName(style.NameLocal) : style.NameLocal;
        var self = sheet.All.FirstOrDefault(s => s.Type == "paragraph" && s.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        if (self == null)
        {
            return "";
        }

        bool Inherits(StyleSheet.StyleInfo s)
        {
            for (var (current, depth) = (sheet.ById(s.BasedOn), 0); current != null && depth < 20; current = sheet.ById(current.BasedOn), depth++)
            {
                if (current.Id == self.Id)
                {
                    return true;
                }
            }

            return false;
        }

        var followers = sheet.All.Where(s => s.Type == "paragraph" && Inherits(s)).Select(s => StyleSheet.Display(s.Name)).Order().ToList();
        var shown = followers.Count > 6 ? string.Join(", ", followers.Take(6)) + $" and {followers.Count - 6} more" : string.Join(", ", followers);
        var normal = self.IsDefault ? " Table cells, headers and footers use it too." : "";
        return followers.Count == 0 ? normal : $" Styles based on it change too unless they set the property themselves: {shown}.{normal}";
    }

    private static string Describe(StyleResolver resolver, Word.Style style, bool paragraph)
    {
        var parts = new List<string>();
        var font = style.Font;
        var latin = Wd.Try(() => font.Name);
        var eastAsia = Wd.Try(() => font.NameFarEast);
        parts.Add(eastAsia != null && eastAsia != latin ? $"{latin}/{eastAsia}" : latin ?? "");
        parts.Add($"{Wd.Try(() => font.Size)}pt");
        if (Wd.Try(() => font.Bold) == -1)
        {
            parts.Add("bold");
        }

        if (Wd.Try(() => font.Italic) == -1)
        {
            parts.Add("italic");
        }

        if (Wd.Try(() => (int)font.Color) is var color && color != (int)Word.WdColor.wdColorAutomatic && color >= 0)
        {
            parts.Add($"color {Colors.Format(color)}");
        }
        else if (color < 0 && color != (int)Word.WdColor.wdColorAutomatic &&
                 Wd.Try(() => font.TextColor.ObjectThemeColor) is var theme && theme != Word.WdThemeColorIndex.wdNotThemeColor)
        {
            // 主题色：Color 读出来是负数编码，按主题色名称显示
            parts.Add($"color {theme.ToString().Replace("wdThemeColor", "").ToLowerInvariant()}");
        }

        if (Wd.Try(() => (Word.Style)style.get_BaseStyle()) is { } baseStyle && Wd.Try(() => baseStyle.NameLocal) is { Length: > 0 })
        {
            parts.Insert(0, $"based on {resolver.Display(baseStyle)}");
        }

        if (paragraph)
        {
            var pf = style.ParagraphFormat;
            var align = pf.Alignment switch
            {
                Word.WdParagraphAlignment.wdAlignParagraphCenter => "center",
                Word.WdParagraphAlignment.wdAlignParagraphRight => "right",
                Word.WdParagraphAlignment.wdAlignParagraphJustify => "justify",
                Word.WdParagraphAlignment.wdAlignParagraphDistribute => "distribute",
                _ => null,
            };
            if (align != null)
            {
                parts.Add(align);
            }

            if (Math.Abs(pf.CharacterUnitFirstLineIndent) >= 0.05)
            {
                parts.Add($"first line {pf.CharacterUnitFirstLineIndent}ch");
            }
            else if (pf.CharacterUnitFirstLineIndent != 0)
            {
                // 0.01 字符是用来盖住基准样式字符缩进的"0"
                parts.Add("first line 0");
            }
            else if (pf.FirstLineIndent != 0)
            {
                parts.Add($"first line {Wd.Round(pf.FirstLineIndent)}pt");
            }

            if (pf.LeftIndent != 0)
            {
                parts.Add($"left {Wd.Round(pf.LeftIndent)}pt");
            }

            if (pf.SpaceBefore != 0 || pf.SpaceAfter != 0)
            {
                parts.Add($"space {Wd.Round(pf.SpaceBefore)}/{Wd.Round(pf.SpaceAfter)}pt");
            }

            parts.Add(pf.LineSpacingRule switch
            {
                Word.WdLineSpacing.wdLineSpaceSingle => "single",
                Word.WdLineSpacing.wdLineSpace1pt5 => "line 1.5",
                Word.WdLineSpacing.wdLineSpaceDouble => "line 2",
                Word.WdLineSpacing.wdLineSpaceMultiple => $"line {Math.Round(pf.LineSpacing / 12, 2)}",
                Word.WdLineSpacing.wdLineSpaceExactly => $"exactly {pf.LineSpacing}pt",
                _ => $"at least {pf.LineSpacing}pt",
            });
            if (pf.OutlineLevel != Word.WdOutlineLevel.wdOutlineLevelBodyText)
            {
                parts.Add($"outline {(int)pf.OutlineLevel}");
            }

            if (pf.KeepWithNext == -1)
            {
                parts.Add("keep with next");
            }
        }

        return string.Join(", ", parts.Where(p => p.Length > 0));
    }

    [McpServerTool(Name = "set_style")]
    [Description("Modify a style (built-in like Normal, Heading 1, Title, Caption, or custom), or create it if it does not exist. " +
        "Every paragraph using the style updates at once — the right way to restyle a whole document. Only given properties change.")]
    public Task<string> SetStyle(
        [Description("Style name (English built-in names or localized ones work).")] string name,
        [Description("For a new style: paragraph | character | table.")] string type = "paragraph",
        [Description("Style it inherits from (new styles default to Normal).")] string? basedOn = null,
        [Description("Style of the paragraph that follows (e.g. Normal after a heading).")] string? nextStyle = null,
        [Description("Latin font.")] string? font = null,
        [Description("East Asian (Chinese) font.")] string? eastAsiaFont = null,
        [Description("Font size in points (五号 10.5, 小四 12, 四号 14, 小三 15, 三号 16, 小二 18, 二号 22).")] double? size = null,
        [Description("Bold.")] bool? bold = null,
        [Description("Italic.")] bool? italic = null,
        [Description("Text color: " + Params.Color)] string? color = null,
        [Description("left | center | right | justify | distribute")] string? align = null,
        [Description("Space before (points or \"1cm\").")] JsonElement? spaceBefore = null,
        [Description("Space after.")] JsonElement? spaceAfter = null,
        [Description("Line spacing: multiple (1.5) or \"20pt\" exact or \"atleast:14pt\".")] JsonElement? lineSpacing = null,
        [Description("First-line indent: points, \"2ch\" (characters) or negative for hanging.")] JsonElement? firstLineIndent = null,
        [Description("Left indent: points or \"2ch\".")] JsonElement? leftIndent = null,
        [Description("Keep with next.")] bool? keepWithNext = null,
        [Description("Page break before.")] bool? pageBreakBefore = null,
        [Description("Outline level 1–9 (10 = body text). Makes paragraphs of this style appear in the navigation pane and TOC.")] int? outlineLevel = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var resolver = new StyleResolver(d);
            var style = resolver.Lookup(name, type);

            // 同名的内置样式可能是另一种类型（中文 Word 里"要点"是字符样式 Strong）：说清楚，不要误改它
            var wanted = type.ToLowerInvariant() switch
            {
                "character" => Word.WdStyleType.wdStyleTypeCharacter,
                "table" => Word.WdStyleType.wdStyleTypeTable,
                _ => Word.WdStyleType.wdStyleTypeParagraph,
            };
            if (style != null && Wd.Try(() => style.Type) is var actual && actual != wanted &&
                !(wanted == Word.WdStyleType.wdStyleTypeParagraph && actual is Word.WdStyleType.wdStyleTypeParagraphOnly or Word.WdStyleType.wdStyleTypeLinked))
            {
                var kind = actual switch
                {
                    Word.WdStyleType.wdStyleTypeCharacter => "character",
                    Word.WdStyleType.wdStyleTypeTable => "table",
                    Word.WdStyleType.wdStyleTypeList => "list",
                    _ => "paragraph",
                };
                throw new McpException($"'{style.NameLocal}' is an existing {kind} style{(Wd.Try(() => style.BuiltIn) == true ? $" (built-in {resolver.EnglishName(style.NameLocal)})" : "")}. " +
                    $"Pass type=\"{kind}\" to change it, or pick another name for a new {type} style.");
            }

            var created = false;
            var rebased = false;
            if (style == null)
            {
                // 段落样式用 ParagraphOnly：普通的 Paragraph 类型会顺带建一个“X 字符”链接样式，还带着光标处段落的格式
                var styleType = type.ToLowerInvariant() switch
                {
                    "character" => Word.WdStyleType.wdStyleTypeCharacter,
                    "table" => Word.WdStyleType.wdStyleTypeTable,
                    _ => Word.WdStyleType.wdStyleTypeParagraphOnly,
                };
                style = d.Styles.Add(name, styleType);
                created = true;
                if (styleType == Word.WdStyleType.wdStyleTypeParagraphOnly)
                {
                    // Styles.Add 以光标所在段落为蓝本（基于它的样式、带着它的格式）。改成基于指定样式，
                    // 再把基准样式的格式整体赋回去：和基准相同的值 Word 不会单独记录，新样式就干净地继承基准
                    var baseStyle = basedOn != null
                        ? resolver.Lookup(basedOn) ?? throw new McpException($"Style '{basedOn}' does not exist.")
                        : d.Styles[Word.WdBuiltinStyle.wdStyleNormal];
                    style.set_BaseStyle(baseStyle.NameLocal);
                    style.Font = baseStyle.Font;
                    style.ParagraphFormat = baseStyle.ParagraphFormat;
                    rebased = true;
                }
            }

            if (basedOn != null && !rebased)
            {
                style.set_BaseStyle((resolver.Lookup(basedOn) ?? throw new McpException($"Style '{basedOn}' does not exist.")).NameLocal);
            }

            if (nextStyle != null)
            {
                style.set_NextParagraphStyle((resolver.Lookup(nextStyle) ?? throw new McpException($"Style '{nextStyle}' does not exist.")).NameLocal);
            }

            var f = style.Font;
            if (font != null)
            {
                f.Name = font;
            }

            if (eastAsiaFont != null)
            {
                f.NameFarEast = eastAsiaFont;
            }

            if (size is { } pt)
            {
                f.Size = (float)pt;
            }

            if (bold is { } b)
            {
                f.Bold = b ? 1 : 0;
            }

            if (italic is { } i)
            {
                f.Italic = i ? 1 : 0;
            }

            if (color != null)
            {
                Units.SetFontColor(f, color);
            }

            if (style.Type == Word.WdStyleType.wdStyleTypeParagraph)
            {
                var pf = style.ParagraphFormat;
                if (align != null)
                {
                    pf.Alignment = Units.Alignment(align);
                }

                if (Units.Points(spaceBefore) is { } before)
                {
                    pf.LineUnitBefore = 0;
                    pf.SpaceBefore = (float)before;
                }

                if (Units.Points(spaceAfter) is { } after)
                {
                    pf.LineUnitAfter = 0;
                    pf.SpaceAfter = (float)after;
                }

                if (lineSpacing is { } ls)
                {
                    FormatTools.ApplyLineSpacing(pf, ls);
                }

                if (Units.Indent(firstLineIndent) is { } first)
                {
                    if (first.Chars)
                    {
                        pf.CharacterUnitFirstLineIndent = (float)first.Value;
                    }
                    else
                    {
                        pf.CharacterUnitFirstLineIndent = 0;
                        pf.FirstLineIndent = (float)first.Value;
                    }
                }

                if (Units.Indent(leftIndent) is { } left)
                {
                    if (left.Chars)
                    {
                        pf.CharacterUnitLeftIndent = (float)left.Value;
                    }
                    else
                    {
                        pf.CharacterUnitLeftIndent = 0;
                        pf.LeftIndent = (float)left.Value;
                    }
                }

                // 样式上写 0 字符 Word 会省略、仍继承基准样式的"2 字符"；0.01 字符（约 0.2 磅）才能盖住。
                // 要在所有缩进都设完之后做：之后再设别的缩进，Word 会重写缩进、把它冲掉
                if (Units.Indent(leftIndent) is { Value: 0 } && InheritsChars(d, style, f => f.CharacterUnitLeftIndent))
                {
                    pf.CharacterUnitLeftIndent = 0.01f;
                }

                if (Units.Indent(firstLineIndent) is { Value: 0 } && InheritsChars(d, style, f => f.CharacterUnitFirstLineIndent))
                {
                    pf.CharacterUnitFirstLineIndent = 0.01f;
                }

                if (keepWithNext is { } kn)
                {
                    pf.KeepWithNext = kn ? -1 : 0;
                }

                if (pageBreakBefore is { } pb)
                {
                    pf.PageBreakBefore = pb ? -1 : 0;
                }

                if (outlineLevel is { } ol)
                {
                    pf.OutlineLevel = (Word.WdOutlineLevel)Math.Clamp(ol, 1, 10);
                }
            }

            return $"{(created ? "Created" : "Updated")} style '{resolver.Display(style, withLocal: true)}': {Describe(resolver, style, style.Type == Word.WdStyleType.wdStyleTypeParagraph)}." +
                   $"{Followers(d, resolver, style)}{Fonts.Note(font, eastAsiaFont)}";
        }, cancellationToken, undo: "set style");

    [McpServerTool(Name = "set_list")]
    [Description("Turn paragraphs into a bulleted or numbered list (or remove list formatting). format sets the number look: \"1.\" \"1)\" \"(1)\" \"a.\" \"A.\" \"i.\" " +
        "\"I.\" \"①\" \"一、\" \"（一）\" \"第1条\" \"第一条\"; bullets use •. Use level to indent items (1 = top). " +
        "Several places (location p:3,8,12) become one list numbered across the paragraphs in between, e.g. clause titles 第一条/第二条 with their own 1. 2. items below.")]
    public Task<string> SetList(
        [Description("Paragraphs to make list items: p:5-9, or p:11,13,15,17 for one list numbered 1–4 across the paragraphs in between; any location works.")] string location,
        [Description("bullet | number | none")] string kind = "bullet",
        [Description("Number format for this level, e.g. \"1.\", \"(a)\", \"一、\", \"第1条\". Bullet character for bullets.")] string? format = null,
        [Description("List level 1–9 for these paragraphs.")] int level = 1,
        [Description("Start number.")] int start = 1,
        [Description("Continue the numbering of the previous list instead of restarting.")] bool continuePrevious = false,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            // 可以列几处（p:3,7,12）：它们编成同一个列表，号码接着往下排
            var targets = new Locator(d).ResolveAll(location);
            if (targets.Count == 0)
            {
                throw new McpException($"Nothing found at '{location}'.");
            }

            var label = targets.Count == 1 ? targets[0].Label : $"{targets.Count} places";
            if (kind.Equals("none", StringComparison.OrdinalIgnoreCase))
            {
                foreach (var t in targets)
                {
                    t.Range.ListFormat.RemoveNumbers(Word.WdNumberType.wdNumberParagraph);
                }

                return $"Removed list formatting from {label}.";
            }

            var bullet = kind.Equals("bullet", StringComparison.OrdinalIgnoreCase);

            // 接着前一个列表编号：沿用它的列表模板。新建的模板和前面的不是同一个列表，Word 会从 1 重新编
            var previous = continuePrevious ? PreviousList(d, targets[0].Range.Start, bullet, format, level) : null;
            var template = previous ?? d.ListTemplates.Add(OutlineNumbered: true);
            string[] bullets = ["•", "◦", "▪"];
            for (var i = 1; i <= 9 && previous == null; i++)
            {
                var lvl = template.ListLevels[i];
                var indent = 21f * i;
                if (bullet)
                {
                    // 先换掉默认的 "%1" 再设成项目符号，否则 Word 报“数值超出范围”
                    lvl.NumberFormat = i == level && format != null ? format : bullets[(i - 1) % 3];
                    lvl.NumberStyle = Word.WdListNumberStyle.wdListNumberStyleBullet;
                }
                else
                {
                    var (numFmt, text) = ListFormat.Parse(i == level ? format : null, i - 1);
                    lvl.NumberFormat = text;
                    lvl.NumberStyle = NumberStyle(numFmt);
                }

                lvl.TrailingCharacter = Word.WdTrailingCharacter.wdTrailingTab;
                lvl.NumberPosition = indent - 21f;
                lvl.TextPosition = indent;
                lvl.TabPosition = indent;
                lvl.StartAt = i == level ? start : 1;
                lvl.Alignment = Word.WdListLevelAlignment.wdListLevelAlignLeft;
            }

            var range = targets[0].Range;
            range.ListFormat.ApplyListTemplateWithLevel(template, ContinuePreviousList: continuePrevious,
                ApplyTo: Word.WdListApplyTo.wdListApplyToWholeList, DefaultListBehavior: Word.WdDefaultListBehavior.wdWord10ListBehavior);
            range.ListFormat.ListLevelNumber = Math.Clamp(level, 1, 9);
            foreach (var other in targets.Skip(1))
            {
                // 同一个列表模板、接着前一个列表编号
                other.Range.ListFormat.ApplyListTemplateWithLevel(template, ContinuePreviousList: true,
                    ApplyTo: Word.WdListApplyTo.wdListApplyToWholeList, DefaultListBehavior: Word.WdDefaultListBehavior.wdWord10ListBehavior);
                other.Range.ListFormat.ListLevelNumber = Math.Clamp(level, 1, 9);
            }

            Wd.Reveal(range);

            // 按段落报编号（p:5-9,11,13 是 7 段，不是 3 处），模型据此核对每题的号
            var listed = targets.SelectMany(t => t.Range.Paragraphs.Cast<Word.Paragraph>()).Select(p => p.Range.ListFormat.ListString).ToList();
            var shown = listed.Count <= 10 ? listed : [.. listed.Take(8), "…", listed[^1]];
            var numbers = bullet ? "" : $" (numbers: {string.Join(", ", shown)})";
            if (targets.Count > 1)
            {
                label = $"{listed.Count} paragraphs";
            }

            var note = targets.Select(t => Wd.SwallowedSpacingNote(t.Range)).FirstOrDefault(n => n.Length > 0);
            return $"{label}: now a {(bullet ? "bulleted" : "numbered")} list at level {level}{numbers}.{note}";
        }, cancellationToken, undo: "set list");

    /// <summary>位置之前最近的同类（编号/项目符号）列表的模板；给了格式时优先找这一级格式相同的（(1) 接着前面的 (1) 编，不接中间的 1.）。</summary>
    private static Word.ListTemplate? PreviousList(Word.Document d, int position, bool bullet, string? format, int level)
    {
        var before = d.Range(0, position).ListParagraphs;
        var wanted = format == null ? null : bullet ? format : ListFormat.Parse(format, level - 1).LvlText;
        Word.ListTemplate? nearest = null;
        for (var i = before.Count; i >= 1 && i > before.Count - 200; i--)
        {
            var list = before[i].Range.ListFormat;
            var isBullet = list.ListType is Word.WdListType.wdListBullet or Word.WdListType.wdListPictureBullet;
            if (isBullet != bullet || list.ListTemplate is not { } template)
            {
                continue;
            }

            if (wanted == null || Wd.Try(() => template.ListLevels[Math.Clamp(level, 1, 9)].NumberFormat) == wanted)
            {
                return template;
            }

            nearest ??= template;
        }

        return nearest;
    }

    internal static Word.WdListNumberStyle NumberStyle(string numFmt) => numFmt switch
    {
        "decimal" => Word.WdListNumberStyle.wdListNumberStyleArabic,
        "decimalZero" => Word.WdListNumberStyle.wdListNumberStyleArabicLZ,
        "upperRoman" => Word.WdListNumberStyle.wdListNumberStyleUppercaseRoman,
        "lowerRoman" => Word.WdListNumberStyle.wdListNumberStyleLowercaseRoman,
        "upperLetter" => Word.WdListNumberStyle.wdListNumberStyleUppercaseLetter,
        "lowerLetter" => Word.WdListNumberStyle.wdListNumberStyleLowercaseLetter,
        // 实测：SimpChinNum3 是"一、二……十一"，SimpChinNum2 是"壹、贰"，Zodiac1 是"甲、乙"
        "chineseCounting" => (Word.WdListNumberStyle)39,
        "chineseLegalSimplified" => (Word.WdListNumberStyle)38,
        "decimalEnclosedCircle" => Word.WdListNumberStyle.wdListNumberStyleNumberInCircle,
        "ideographTraditional" => (Word.WdListNumberStyle)30,
        "bullet" => Word.WdListNumberStyle.wdListNumberStyleBullet,
        _ => Word.WdListNumberStyle.wdListNumberStyleArabic,
    };

    [McpServerTool(Name = "set_heading_numbering")]
    [Description("Automatic multi-level numbering for headings (linked to the Heading 1–9 styles, so it updates as headings are added or moved and shows in the TOC). " +
        "scheme: \"1.1.1\" (1 / 1.1 / 1.1.1), \"chapter\" (第1章 / 1.1 / 1.1.1), \"chinese\" (一、/（一）/ 1. /（1）), \"none\" (remove), " +
        "or give formats per level in Word syntax, e.g. [\"Chapter %1\", \"%1.%2\", \"%1.%2.%3\"]; use 一 or 壹 or a or i in place of 1 for other number styles of that level.")]
    public Task<string> SetHeadingNumbering(
        [Description("1.1.1 | chapter | chinese | none")] string scheme = "1.1.1",
        [Description("Custom formats per level (overrides scheme), using %1…%9 for the level numbers.")] string[]? formats = null,
        [Description("How many heading levels to number (1–9).")] int levels = 3,
        [Description("Separator after the number: space | tab | none (default: none for chinese, space otherwise).")] string? separator = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var resolver = new StyleResolver(d);
            levels = Math.Clamp(levels, 1, 9);
            if (scheme.Equals("none", StringComparison.OrdinalIgnoreCase) && formats == null)
            {
                for (var i = 1; i <= 9; i++)
                {
                    var heading = resolver.Lookup($"heading {i}");
                    Wd.Try(() =>
                    {
                        heading?.LinkToListTemplate(null);
                        return true;
                    });
                }

                return "Removed heading numbering.";
            }

            var spec = formats ?? scheme.ToLowerInvariant() switch
            {
                "chapter" => ["第%1章", "%1.%2", "%1.%2.%3", "%1.%2.%3.%4", "%1.%2.%3.%4.%5", "%1.%2.%3.%4.%5.%6"],
                "chinese" => ["一、", "（一）", "%3.", "（%4）", "%5)", "%6)"],
                _ => ["%1", "%1.%2", "%1.%2.%3", "%1.%2.%3.%4", "%1.%2.%3.%4.%5", "%1.%2.%3.%4.%5.%6", "%1.%2.%3.%4.%5.%6.%7", "%1.%2.%3.%4.%5.%6.%7.%8", "%1.%2.%3.%4.%5.%6.%7.%8.%9"],
            };

            var template = d.ListTemplates.Add(OutlineNumbered: true);
            var examples = new List<string>();
            for (var i = 1; i <= Math.Min(levels, spec.Length); i++)
            {
                var (text, numFmt) = HeadingLevel(spec[i - 1], i);
                var lvl = template.ListLevels[i];
                lvl.NumberFormat = text;
                lvl.NumberStyle = NumberStyle(numFmt);
                lvl.TrailingCharacter = (separator ?? (scheme.Equals("chinese", StringComparison.OrdinalIgnoreCase) && formats == null ? "none" : "space")).ToLowerInvariant() switch
                {
                    "tab" => Word.WdTrailingCharacter.wdTrailingTab,
                    "none" => Word.WdTrailingCharacter.wdTrailingNone,
                    _ => Word.WdTrailingCharacter.wdTrailingSpace,
                };
                lvl.NumberPosition = 0;
                lvl.TextPosition = 0;
                lvl.TabPosition = 0;
                lvl.StartAt = 1;
                lvl.ResetOnHigher = i - 1;
                var heading = resolver.Lookup($"heading {i}") ?? throw new McpException($"Heading {i} style is missing.");
                lvl.LinkedStyle = heading.NameLocal;
                examples.Add(text);
            }

            for (var i = 1; i <= Math.Min(levels, spec.Length); i++)
            {
                resolver.Lookup($"heading {i}")!.LinkToListTemplate(template, i);
            }

            return $"Headings 1–{Math.Min(levels, spec.Length)} are numbered: {string.Join("  ", examples.Select(e => $"\"{e}\""))}. Check with get_outline.";
        }, cancellationToken, undo: "heading numbering");

    /// <summary>基准样式链上有按字符的缩进（中文模板正文常见的"首行缩进 2 字符"）。</summary>
    private static bool InheritsChars(Word.Document d, Word.Style style, Func<Word.ParagraphFormat, float> chars)
    {
        // BaseStyle 读出来可能是样式对象，也可能只是样式名
        Word.Style? BaseOf(Word.Style s) => Wd.Try(() => s.get_BaseStyle()) switch
        {
            Word.Style found => found,
            string { Length: > 0 } name => Wd.Try(() => d.Styles[name]),
            _ => null,
        };

        var current = BaseOf(style);
        for (var depth = 0; current != null && depth < 10; depth++)
        {
            // 正文样式的"基准样式"是个空样式对象，读它的格式会报"样式定义是空的"，到此为止
            var level = current;
            if (Wd.Try(() => level.ParagraphFormat) is not { } format)
            {
                return false;
            }

            // 读不到时 Word 返回 9999999 之类的"未定义"值，只认正常范围内的字符数
            if (Wd.Try(() => chars(format)) is { } value && Math.Abs(value) >= 0.05 && Math.Abs(value) < 100)
            {
                return true;
            }

            current = BaseOf(current);
        }

        return false;
    }

    /// <summary>
    /// 标题级别的格式："%1.%2" 原样使用；用 一/壹/a/A/i/I/①/甲 写在本级位置（如"第一章"）表示本级的编号样式；
    /// 只写了本级数字（如"第1章"）时把它换成 %n。
    /// </summary>
    private static (string Text, string NumFmt) HeadingLevel(string format, int level)
    {
        if (format.Contains('%'))
        {
            return (format, "decimal");
        }

        var (style, text) = ListFormat.Parse(format, level - 1);
        return (text, style);
    }
}
