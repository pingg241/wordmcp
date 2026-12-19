using System.Text.Json;
using ModelContextProtocol.Server;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class FormatTools(WordSession word)
{
    [McpServerTool(Name = "format_text")]
    [Description("Character formatting for text at a location (use text:\"…\"#all to format every occurrence). Only the given properties change. " +
        "clear=true first removes direct formatting so the text follows its style again.")]
    public Task<string> FormatText(
        [Description(Params.Location)] string location,
        [Description("Bold on/off.")] bool? bold = null,
        [Description("Italic on/off.")] bool? italic = null,
        [Description("single | double | thick | dotted | dash | wave | words | none")] string? underline = null,
        [Description("Strikethrough on/off.")] bool? strike = null,
        [Description("Text color: " + Params.Color + " 'auto' resets.")] string? color = null,
        [Description("Highlight: yellow, green, cyan, pink, blue, red, gray, darkblue, teal, violet, darkred, darkyellow, black, white, none.")] string? highlight = null,
        [Description("Character shading (background) color, any color; 'none' removes.")] string? shading = null,
        [Description("Font size in points.")] double? size = null,
        [Description("Font for Latin text (also used for Chinese when it is a Chinese font).")] string? font = null,
        [Description("Font for East Asian (Chinese/Japanese/Korean) text.")] string? eastAsiaFont = null,
        [Description("Superscript on/off.")] bool? superscript = null,
        [Description("Subscript on/off.")] bool? subscript = null,
        [Description("All caps on/off.")] bool? caps = null,
        [Description("Small caps on/off.")] bool? smallCaps = null,
        [Description("Hidden text on/off.")] bool? hidden = null,
        [Description("Character spacing in points (negative condenses).")] double? spacing = null,
        [Description("Character style to apply (e.g. Strong, Emphasis, Hyperlink, or a custom one).")] string? style = null,
        [Description("Turn the text into a hyperlink to this URL, or #bookmark for an internal link.")] string? link = null,
        [Description("Remove direct character formatting first.")] bool clear = false,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var targets = new Locator(d).ResolveAll(location);
            Word.Style? charStyle = style != null
                ? new StyleResolver(d).Lookup(style, "character") ?? throw new McpException($"Style '{style}' does not exist; see list_styles.")
                : null;
            foreach (var target in targets)
            {
                var range = target.Range;
                var f = range.Font;
                if (clear)
                {
                    f.Reset();
                }

                if (charStyle != null)
                {
                    range.set_Style(charStyle);
                }

                if (bold is { } b)
                {
                    f.Bold = b ? 1 : 0;
                }

                if (italic is { } i)
                {
                    f.Italic = i ? 1 : 0;
                }

                if (underline != null)
                {
                    f.Underline = Units.Underline(underline);
                }

                if (strike is { } s)
                {
                    f.StrikeThrough = s ? 1 : 0;
                }

                if (color != null)
                {
                    Units.SetFontColor(f, color);
                }

                if (highlight != null)
                {
                    range.HighlightColorIndex = Units.Highlight(highlight);
                }

                if (shading != null)
                {
                    f.Shading.BackgroundPatternColor = (Word.WdColor)Units.Bgr(shading);
                }

                if (size is { } pt)
                {
                    f.Size = (float)pt;
                }

                if (font != null)
                {
                    f.Name = font;
                }

                if (eastAsiaFont != null)
                {
                    f.NameFarEast = eastAsiaFont;
                }

                if (superscript is { } sup)
                {
                    f.Superscript = sup ? 1 : 0;
                }

                if (subscript is { } sub)
                {
                    f.Subscript = sub ? 1 : 0;
                }

                if (caps is { } c)
                {
                    f.AllCaps = c ? 1 : 0;
                }

                if (smallCaps is { } sc)
                {
                    f.SmallCaps = sc ? 1 : 0;
                }

                if (hidden is { } h)
                {
                    f.Hidden = h ? 1 : 0;
                }

                if (spacing is { } sp)
                {
                    f.Spacing = (float)sp;
                }

                if (link != null)
                {
                    if (link.StartsWith('#'))
                    {
                        d.Hyperlinks.Add(range, SubAddress: link[1..]);
                    }
                    else
                    {
                        d.Hyperlinks.Add(range, Address: link);
                    }
                }
            }

            if (targets.Count > 0)
            {
                Wd.Reveal(targets[0].Range);
            }

            return (targets.Count == 1 ? $"Formatted {targets[0].Label}." : $"Formatted {targets.Count} ranges.") + Fonts.Note(font, eastAsiaFont);
        }, cancellationToken, undo: "format text");

    [McpServerTool(Name = "format_paragraph")]
    [Description("Paragraph formatting for the paragraphs at a location: style, alignment, indents (\"2ch\" = characters, e.g. Chinese first-line indent), " +
        "spacing, line spacing, tab stops, pagination, outline level, shading, borders, plus the font of the whole paragraph (font, size, bold, italic, color) " +
        "so one call styles a title line. Only the given properties change.")]
    public Task<string> FormatParagraph(
        [Description(Params.Location)] string location,
        [Description("Paragraph style (e.g. Heading 2, Title, Quote, List Paragraph, Normal, or a custom one).")] string? style = null,
        [Description("left | center | right | justify | distribute")] string? align = null,
        [Description("Left indent: " + Units.LengthHelp + ", or \"2ch\".")] JsonElement? leftIndent = null,
        [Description("Right indent: " + Units.LengthHelp + ", or \"2ch\".")] JsonElement? rightIndent = null,
        [Description("First-line indent (negative = hanging): " + Units.LengthHelp + ", or \"2ch\" for two characters.")] JsonElement? firstLineIndent = null,
        [Description("Space before in points (or \"1cm\"; \"0.5line\" not supported).")] JsonElement? spaceBefore = null,
        [Description("Space after in points.")] JsonElement? spaceAfter = null,
        [Description("Line spacing: a multiple like 1, 1.15, 1.5, 2; or exact points as \"20pt\"; or \"atleast:14pt\".")] JsonElement? lineSpacing = null,
        [Description("Keep with next paragraph.")] bool? keepWithNext = null,
        [Description("Keep lines together.")] bool? keepTogether = null,
        [Description("Page break before.")] bool? pageBreakBefore = null,
        [Description("Widow/orphan control.")] bool? widowControl = null,
        [Description("Outline level 1–9, or 10 for body text.")] int? outlineLevel = null,
        [Description("Paragraph shading color; 'none' removes.")] string? shading = null,
        [Description("Paragraph borders. " + BorderSpec.Help)] string? borders = null,
        [Description("Border color.")] string? borderColor = null,
        [Description("Border width in points (0.25–6).")] double? borderWidth = null,
        [Description(TabSpec.Help)] string? tabStops = null,
        [Description("Font of the whole paragraph text (Latin, and Chinese too when it is a Chinese font).")] string? font = null,
        [Description("East Asian font of the whole paragraph text.")] string? eastAsiaFont = null,
        [Description("Font size of the whole paragraph text (points).")] double? size = null,
        [Description("Bold the whole paragraph text.")] bool? bold = null,
        [Description("Italic for the whole paragraph text.")] bool? italic = null,
        [Description("Text color of the whole paragraph: " + Params.Color)] string? color = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var targets = new Locator(d).ResolveAll(location);
            Word.Style? paragraphStyle = style != null
                ? new StyleResolver(d).Lookup(style) ?? throw new McpException($"Style '{style}' does not exist; see list_styles.")
                : null;
            foreach (var target in targets)
            {
                var range = target.Range;
                if (paragraphStyle != null)
                {
                    range.Paragraphs.set_Style(paragraphStyle);
                }

                var pf = range.ParagraphFormat;
                if (align != null)
                {
                    pf.Alignment = Units.Alignment(align);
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

                if (Units.Indent(rightIndent) is { } right)
                {
                    if (right.Chars)
                    {
                        pf.CharacterUnitRightIndent = (float)right.Value;
                    }
                    else
                    {
                        pf.CharacterUnitRightIndent = 0;
                        pf.RightIndent = (float)right.Value;
                    }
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
                    ApplyLineSpacing(pf, ls);
                }

                if (keepWithNext is { } kn)
                {
                    pf.KeepWithNext = kn ? -1 : 0;
                }

                if (keepTogether is { } kt)
                {
                    pf.KeepTogether = kt ? -1 : 0;
                }

                if (pageBreakBefore is { } pb)
                {
                    pf.PageBreakBefore = pb ? -1 : 0;
                }

                if (widowControl is { } wc)
                {
                    pf.WidowControl = wc ? -1 : 0;
                }

                if (outlineLevel is { } ol)
                {
                    pf.OutlineLevel = (Word.WdOutlineLevel)Math.Clamp(ol, 1, 10);
                }

                if (shading != null)
                {
                    pf.Shading.BackgroundPatternColor = (Word.WdColor)Units.Bgr(shading);
                }

                if (borders != null)
                {
                    ApplyBorders(pf.Borders, borders, borderColor, borderWidth);
                }

                if (tabStops != null)
                {
                    TabSpec.Apply(pf, tabStops, ContentInserter.TextWidth(range));
                }

                // 整段文字的字体：不含段落标记，免得改到后面接着输入的文字。
                // 带编号的段落（标题编号、列表项）例外：编号的字体颜色跟段落标记走，不改标记的话"所有标题改黑色"后编号还是原来的颜色
                var text = range.Duplicate;
                var numbered = Wd.Try(() => text.Paragraphs.Last.Range.ListFormat.ListType != Word.WdListType.wdListNoNumbering);
                if (text.End > text.Start && text.Characters.Last.Text == "\r" && !numbered)
                {
                    text.MoveEnd(Word.WdUnits.wdCharacter, -1);
                }

                var f = text.Font;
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
            }

            if (targets.Count > 0)
            {
                Wd.Reveal(targets[0].Range);
            }

            var spacingNote = spaceBefore != null || spaceAfter != null
                ? targets.Select(t => Wd.SwallowedSpacingNote(t.Range)).FirstOrDefault(n => n.Length > 0)
                : null;
            return (targets.Count == 1 ? $"Formatted {targets[0].Label}." : $"Formatted {targets.Count} ranges.") + Fonts.Note(font, eastAsiaFont) + spacingNote;
        }, cancellationToken, undo: "format paragraph");

    internal static void ApplyLineSpacing(Word.ParagraphFormat pf, JsonElement value)
    {
        if (value.ValueKind == JsonValueKind.Number)
        {
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
            pf.LineSpacing = (float)(value.GetDouble() * 12);
            return;
        }

        var text = value.GetString()?.Trim().ToLowerInvariant() ?? "";
        if (double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var multiple))
        {
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
            pf.LineSpacing = (float)(multiple * 12);
        }
        else if (text.StartsWith("atleast", StringComparison.Ordinal) || text.StartsWith(">=", StringComparison.Ordinal))
        {
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceAtLeast;
            pf.LineSpacing = (float)Markdown.MdAttrs.Points(text.Replace("atleast", "", StringComparison.Ordinal).TrimStart(':', '>', '=', ' '));
        }
        else
        {
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            pf.LineSpacing = (float)Markdown.MdAttrs.Points(text.Replace("exact", "", StringComparison.Ordinal).TrimStart(':', ' '));
        }
    }

    /// <summary>段落边框，写法见 <see cref="BorderSpec"/>；insideH 是相邻同格式段落之间的线，段落没有竖线。</summary>
    internal static void ApplyBorders(Word.Borders target, string spec, string? color, double? width)
    {
        foreach (var (side, line) in BorderSpec.Parse(spec, color, width).Sides)
        {
            Word.WdBorderType? type = side switch
            {
                "top" => Word.WdBorderType.wdBorderTop,
                "bottom" => Word.WdBorderType.wdBorderBottom,
                "left" => Word.WdBorderType.wdBorderLeft,
                "right" => Word.WdBorderType.wdBorderRight,
                "insideH" => Word.WdBorderType.wdBorderHorizontal,
                _ => null,
            };
            if ((type is { } t ? Wd.Try(() => target[t]) : null) is not { } border)
            {
                // "none"、"all" 会连带点到段落没有的边，关掉时忽略，要画时报错
                if (line.On && !spec.Contains("all", StringComparison.OrdinalIgnoreCase))
                {
                    throw new McpException($"'{side}' borders are not available for paragraphs.");
                }

                continue;
            }

            BorderSpec.Apply(border, line);
        }
    }
}
