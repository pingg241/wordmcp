using System.Globalization;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class LayoutTools(WordSession word)
{
    // 常用纸张（纵向的宽 × 高，磅）
    private static readonly Dictionary<string, (double Width, double Height)> Papers = new(StringComparer.OrdinalIgnoreCase)
    {
        ["A3"] = (841.9, 1190.55), ["A4"] = (595.3, 841.9), ["A5"] = (419.55, 595.3), ["A6"] = (297.65, 419.55),
        ["B4"] = (728.5, 1031.8), ["B5"] = (515.9, 728.5), ["B5-ISO"] = (498.9, 708.7), ["16K"] = (524.4, 737.0), ["32K"] = (368.5, 524.4),
        ["Letter"] = (612, 792), ["Legal"] = (612, 1008), ["Executive"] = (522, 756), ["Tabloid"] = (792, 1224),
    };

    [McpServerTool(Name = "page_setup")]
    [Description("Page layout of one section or the whole document: paper, orientation, margins, columns, header/footer distance, line numbers, " +
        "different first page / odd-even headers, vertical alignment, chars-per-line grid. Only given properties change. Lengths: " + Units.LengthHelp + ".")]
    public Task<string> PageSetup(
        [Description("Section number, or \"all\".")] string section = "all",
        [Description("A4, A3, A5, B5, 16K, Letter, Legal … or \"21cm x 29.7cm\".")] string? paper = null,
        [Description("portrait | landscape")] string? orientation = null,
        [Description("All four margins at once.")] JsonElement? margins = null,
        [Description("Top margin.")] JsonElement? top = null,
        [Description("Bottom margin.")] JsonElement? bottom = null,
        [Description("Left margin.")] JsonElement? left = null,
        [Description("Right margin.")] JsonElement? right = null,
        [Description("Binding gutter.")] JsonElement? gutter = null,
        [Description("Header distance from the page edge.")] JsonElement? headerDistance = null,
        [Description("Footer distance from the page edge.")] JsonElement? footerDistance = null,
        [Description("Number of text columns.")] int? columns = null,
        [Description("Space between columns.")] JsonElement? columnSpacing = null,
        [Description("Vertical line between columns.")] bool? columnLine = null,
        [Description("Different header/footer on the first page of the section.")] bool? differentFirstPage = null,
        [Description("Different odd and even page headers/footers (whole document).")] bool? differentOddEven = null,
        [Description("Line numbers in the margin: none | continuous | page | section.")] string? lineNumbers = null,
        [Description("Vertical alignment of text on the page: top | center | justify | bottom.")] string? verticalAlign = null,
        [Description("Mirror margins (inside/outside) for double-sided printing.")] bool? mirrorMargins = null,
        [Description("How the section starts: newPage | continuous | oddPage | evenPage | newColumn.")] string? sectionStart = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var sections = Sections(d, section);
            var singleColumn = false;
            var startsBefore = d.Sections.Cast<Word.Section>().Select(s => s.PageSetup.SectionStart).ToList();
            foreach (var s in sections)
            {
                var ps = s.PageSetup;
                if (paper != null)
                {
                    // 按当前方向设纸张大小；要换方向的话由下面切换 Orientation，Word 自己对调宽高
                    // （先按目标方向设好宽高再切换，Word 又会对调回去，结果方向标记是横向、纸却是竖的）
                    var (w, h) = Paper(paper);
                    var landscapeNow = ps.Orientation == Word.WdOrientation.wdOrientLandscape;
                    ps.PageWidth = (float)(landscapeNow ? Math.Max(w, h) : Math.Min(w, h));
                    ps.PageHeight = (float)(landscapeNow ? Math.Min(w, h) : Math.Max(w, h));
                }

                if (orientation != null)
                {
                    var landscape = orientation.Trim().ToLowerInvariant() switch
                    {
                        "landscape" or "horizontal" => true,
                        "portrait" or "vertical" => false,
                        _ => throw new McpException($"Invalid orientation '{orientation}'. Use portrait or landscape."),
                    };
                    if ((ps.Orientation == Word.WdOrientation.wdOrientLandscape) != landscape)
                    {
                        // 换方向时 Word 自己对调宽高（和页边距）
                        ps.Orientation = landscape ? Word.WdOrientation.wdOrientLandscape : Word.WdOrientation.wdOrientPortrait;
                    }

                    // 方向标记和实际宽高对不上（文档本来就是这样）时按要求的方向摆正
                    if (landscape != (ps.PageWidth > ps.PageHeight) && Math.Abs(ps.PageWidth - ps.PageHeight) > 1)
                    {
                        var (pw, ph) = (ps.PageWidth, ps.PageHeight);
                        ps.PageHeight = pw;
                        ps.PageWidth = ph;
                    }
                }

                if (Units.Points(margins) is { } all)
                {
                    ps.TopMargin = ps.BottomMargin = ps.LeftMargin = ps.RightMargin = (float)all;
                }

                Set(top, v => ps.TopMargin = v);
                Set(bottom, v => ps.BottomMargin = v);
                Set(left, v => ps.LeftMargin = v);
                Set(right, v => ps.RightMargin = v);
                Set(gutter, v => ps.Gutter = v);
                Set(headerDistance, v => ps.HeaderDistance = v);
                Set(footerDistance, v => ps.FooterDistance = v);

                if (mirrorMargins is { } mirror)
                {
                    ps.MirrorMargins = mirror ? -1 : 0;
                }

                if (columns is { } count)
                {
                    ps.TextColumns.SetCount(Math.Clamp(count, 1, 12));
                    ps.TextColumns.EvenlySpaced = -1;
                }

                // 只有一栏时 Word 不让设栏间距（报“只有一列文本时无法设置宽度或间距”），跳过并说明
                if (columnSpacing != null && ps.TextColumns.Count < 2)
                {
                    singleColumn = true;
                }
                else
                {
                    Set(columnSpacing, v => ps.TextColumns.Spacing = v);
                }
                if (columnLine is { } line)
                {
                    ps.TextColumns.LineBetween = line ? -1 : 0;
                }

                if (differentFirstPage is { } first)
                {
                    ps.DifferentFirstPageHeaderFooter = first ? -1 : 0;
                }

                if (differentOddEven is { } oddEven)
                {
                    ps.OddAndEvenPagesHeaderFooter = oddEven ? -1 : 0;
                }

                if (lineNumbers != null)
                {
                    var numbering = ps.LineNumbering;
                    var mode = lineNumbers.Trim().ToLowerInvariant();
                    numbering.Active = mode == "none" ? 0 : -1;
                    if (mode != "none")
                    {
                        numbering.RestartMode = mode switch
                        {
                            "page" => Word.WdNumberingRule.wdRestartPage,
                            "section" => Word.WdNumberingRule.wdRestartSection,
                            _ => Word.WdNumberingRule.wdRestartContinuous,
                        };
                    }
                }

                if (verticalAlign != null)
                {
                    ps.VerticalAlignment = verticalAlign.Trim().ToLowerInvariant() switch
                    {
                        "center" or "middle" => Word.WdVerticalAlignment.wdAlignVerticalCenter,
                        "justify" => Word.WdVerticalAlignment.wdAlignVerticalJustify,
                        "bottom" => Word.WdVerticalAlignment.wdAlignVerticalBottom,
                        _ => Word.WdVerticalAlignment.wdAlignVerticalTop,
                    };
                }

                if (sectionStart != null)
                {
                    ps.SectionStart = sectionStart.Trim().ToLowerInvariant() switch
                    {
                        "continuous" => Word.WdSectionStart.wdSectionContinuous,
                        "oddpage" or "odd" => Word.WdSectionStart.wdSectionOddPage,
                        "evenpage" or "even" => Word.WdSectionStart.wdSectionEvenPage,
                        "newcolumn" or "column" => Word.WdSectionStart.wdSectionNewColumn,
                        _ => Word.WdSectionStart.wdSectionNewPage,
                    };
                }
            }

            if (sectionStart == null)
            {
                RestoreContinuous(d, startsBefore);
            }

            return string.Join("\n", sections.Select(Describe)) +
                (singleColumn ? "\ncolumnSpacing was skipped: it only applies to sections with 2 or more columns (pass columns too)." : "");
        }, cancellationToken, undo: "page setup");

    [McpServerTool(Name = "set_header_footer")]
    [Description("Set the header or footer text (markdown; [[page]] [[pages]] [[sectionpages]] for page numbers, [[field DATE \\@ \"yyyy-MM-dd\"]], " +
        "{align=center|right}, tab-separated left/center/right parts with \\t), page-number format and start, the header's bottom line, and linking to the previous section. " +
        "E.g. footer \"第 [[page]] 页 / 共 [[pages]] 页 {align=center}\". Empty text clears it.")]
    public Task<string> SetHeaderFooter(
        [Description("header | footer")] string kind = "footer",
        [Description("Markdown content; omit to keep the current content.")] string? text = null,
        [Description("Section number, or \"all\".")] string section = "all",
        [Description("primary (all pages) | first (first page, turns on 'different first page') | even (even pages, turns on 'different odd & even')")] string which = "primary",
        [Description("Page number format: 1 | i | I | a | A | 一 (Chinese) | ① | -1- (number in dashes).")] string? pageNumberFormat = null,
        [Description("Restart page numbering at this number in the section(s).")] int? pageNumberStart = null,
        [Description("Continue page numbering from the previous section.")] bool? continueNumbering = null,
        [Description("Header only: show the line under the header (the Header style's bottom border).")] bool? line = null,
        [Description("Link to the previous section's header/footer (sections 2+).")] bool? linkToPrevious = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var header = kind.Trim().ToLowerInvariant() switch
            {
                "header" => true,
                "footer" => false,
                _ => throw new McpException($"Invalid kind '{kind}'. Use header or footer."),
            };
            var index = which.Trim().ToLowerInvariant() switch
            {
                "first" or "firstpage" => Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
                "even" or "evenpages" => Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages,
                _ => Word.WdHeaderFooterIndex.wdHeaderFooterPrimary,
            };
            var sections = Sections(d, section);
            var done = new List<string>();
            foreach (var s in sections)
            {
                if (index == Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage)
                {
                    s.PageSetup.DifferentFirstPageHeaderFooter = -1;
                }
                else if (index == Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages)
                {
                    s.PageSetup.OddAndEvenPagesHeaderFooter = -1;
                }

                var hf = header ? s.Headers[index] : s.Footers[index];
                if (linkToPrevious is { } link && s.Index > 1)
                {
                    hf.LinkToPrevious = link;
                }
                else if (text != null && s.Index > 1 && hf.LinkToPrevious && sections.Count < d.Sections.Count)
                {
                    // 只改这一节时先断开和上一节的链接，否则改的其实是上一节的
                    hf.LinkToPrevious = false;
                }

                if (text != null && !(s.Index > 1 && hf.LinkToPrevious))
                {
                    if (text.Trim().Length == 0)
                    {
                        hf.Range.Text = "";
                    }
                    else
                    {
                        // 没指定样式的段落用页眉 / 页脚样式（带居中、右对齐制表位），不是正文样式
                        var style = header ? "header" : "footer";
                        var blocks = Markdown.MdParser.Parse(text).Select(b => b is Markdown.MdPara { Kind: Markdown.MdParaKind.Normal } p && !p.Attrs.Has("style")
                            ? p with { Attrs = new Markdown.MdAttrs([.. p.Attrs.Values, new("style", style)], p.Attrs.Id, inline: false) }
                            : b).ToList();
                        new ContentInserter(d).Insert(blocks, new Target(hf.Range, true, kind), "replace", "latex", null);
                    }
                }

                if (line is { } show && header && !(s.Index > 1 && hf.LinkToPrevious))
                {
                    foreach (Word.Paragraph p in hf.Range.Paragraphs)
                    {
                        p.Borders[Word.WdBorderType.wdBorderBottom].LineStyle = show ? Word.WdLineStyle.wdLineStyleSingle : Word.WdLineStyle.wdLineStyleNone;
                    }
                }

                var numbers = hf.PageNumbers;
                if (pageNumberFormat != null)
                {
                    numbers.NumberStyle = PageNumberStyle(pageNumberFormat);
                }

                if (pageNumberStart is { } start)
                {
                    numbers.RestartNumberingAtSection = true;
                    numbers.StartingNumber = start;
                }
                else if (continueNumbering == true)
                {
                    numbers.RestartNumberingAtSection = false;
                }
            }

            d.Fields.Update();
            var first = sections[0];
            var current = header ? first.Headers[index] : first.Footers[index];
            done.Add($"{kind} ({which}) of {(sections.Count == d.Sections.Count ? "all sections" : $"section {string.Join(", ", sections.Select(s => s.Index))}")}: " +
                $"\"{Wd.Truncate(Wd.CleanText(current.Range.Text).Trim(), 120)}\"");
            return string.Join("\n", done) + (text != null ? Fonts.NoteForMarkdown(text) : "");
        }, cancellationToken, undo: $"{kind}", timeout: TimeSpan.FromSeconds(90));

    [McpServerTool(Name = "set_watermark")]
    [Description("Add a diagonal (or horizontal) text watermark behind the text on every page, e.g. 机密 / DRAFT / 样稿; remove=true deletes watermarks.")]
    public Task<string> SetWatermark(
        [Description("Watermark text.")] string? text = null,
        [Description("Remove existing watermarks.")] bool remove = false,
        [Description("Color (default light gray #D9D9D9).")] string color = "#D9D9D9",
        [Description("Font (default 宋体 for CJK text, Calibri otherwise).")] string? font = null,
        [Description("Transparency 0–1 (default 0.5).")] double transparency = 0.5,
        [Description("diagonal | horizontal")] string layout = "diagonal",
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var removed = 0;
            foreach (Word.Section s in d.Sections)
            {
                foreach (Word.HeaderFooter hf in s.Headers)
                {
                    var names = new List<string>();
                    foreach (Word.Shape shape in hf.Shapes)
                    {
                        if (shape.Name.StartsWith("PowerPlusWaterMarkObject", StringComparison.Ordinal) || shape.Name.StartsWith("WordMcpWatermark", StringComparison.Ordinal))
                        {
                            names.Add(shape.Name);
                        }
                    }

                    foreach (var name in names)
                    {
                        // 各节的页眉链接在一起时同一个形状会出现多次：删过的跳过
                        if (Wd.Try(() =>
                            {
                                hf.Shapes.Range(name).Delete();
                                return true;
                            }))
                        {
                            removed++;
                        }
                    }
                }
            }

            if (remove || string.IsNullOrWhiteSpace(text))
            {
                return removed > 0 ? $"Removed {removed} watermark(s)." : "There was no watermark.";
            }

            var cjk = text.Any(c => c >= 0x3000);
            var face = font ?? (cjk ? "宋体" : "Calibri");
            var added = 0;
            foreach (Word.Section s in d.Sections)
            {
                foreach (Word.HeaderFooter hf in s.Headers)
                {
                    if (!hf.Exists || (s.Index > 1 && hf.LinkToPrevious))
                    {
                        continue;
                    }

                    var setup = s.PageSetup;
                    var width = setup.PageWidth - setup.LeftMargin - setup.RightMargin;
                    var shape = hf.Shapes.AddTextEffect(Microsoft.Office.Core.MsoPresetTextEffect.msoTextEffect1, text, face, 40,
                        MsoTriState.msoFalse, MsoTriState.msoFalse, 0, 0, hf.Range);
                    shape.Name = $"PowerPlusWaterMarkObject{Random.Shared.Next(100000, 999999)}";
                    shape.TextEffect.NormalizedHeight = MsoTriState.msoFalse;
                    shape.Line.Visible = MsoTriState.msoFalse;
                    shape.Fill.Visible = MsoTriState.msoTrue;
                    shape.Fill.Solid();
                    shape.Fill.ForeColor.RGB = Units.Bgr(color);
                    shape.Fill.Transparency = (float)Math.Clamp(transparency, 0, 1);
                    shape.LockAspectRatio = MsoTriState.msoTrue;
                    var diagonal = !layout.Equals("horizontal", StringComparison.OrdinalIgnoreCase);
                    var targetWidth = diagonal ? width * 0.85 : width * 0.75;
                    var ratio = shape.Height / Math.Max(shape.Width, 1);
                    shape.Width = (float)targetWidth;
                    shape.Height = (float)(targetWidth * ratio);
                    shape.Rotation = diagonal ? 315 : 0;
                    shape.WrapFormat.AllowOverlap = -1;
                    shape.WrapFormat.Side = Word.WdWrapSideType.wdWrapBoth;
                    shape.WrapFormat.Type = Word.WdWrapType.wdWrapBehind;
                    shape.RelativeHorizontalPosition = Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionMargin;
                    shape.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionMargin;
                    shape.Left = (float)Word.WdShapePosition.wdShapeCenter;
                    shape.Top = (float)Word.WdShapePosition.wdShapeCenter;
                    added++;
                }
            }

            return $"Added watermark \"{text}\"{(removed > 0 ? $" (replacing {removed} old one(s))" : "")}.{Fonts.Note(font)}";
        }, cancellationToken, undo: "watermark", timeout: TimeSpan.FromSeconds(90));

    /// <summary>
    /// 相邻两节方向/纸张不同时 Word 会把"连续"分节符改成"下一页"。逐节设置的中途两节暂时不同，改完又一样了，
    /// 分节符却留在"下一页"（标题和正文被拆到两页）。纸张一致的就改回连续。
    /// </summary>
    private static void RestoreContinuous(Word.Document d, List<Word.WdSectionStart> before)
    {
        var all = d.Sections.Cast<Word.Section>().ToList();
        for (var i = 1; i < all.Count && i < before.Count; i++)
        {
            var (ps, previous) = (all[i].PageSetup, all[i - 1].PageSetup);
            if (before[i] == Word.WdSectionStart.wdSectionContinuous && ps.SectionStart != before[i] &&
                Math.Abs(ps.PageWidth - previous.PageWidth) < 1 && Math.Abs(ps.PageHeight - previous.PageHeight) < 1)
            {
                ps.SectionStart = Word.WdSectionStart.wdSectionContinuous;
            }
        }
    }

    private static List<Word.Section> Sections(Word.Document d, string spec)
    {
        var all = d.Sections.Cast<Word.Section>().ToList();
        if (spec.Trim().Equals("all", StringComparison.OrdinalIgnoreCase) || spec.Trim().Length == 0)
        {
            return all;
        }

        var result = new List<Word.Section>();
        foreach (var part in spec.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            var bits = part.Split('-', StringSplitOptions.TrimEntries);
            var to = 0;
            if (!int.TryParse(bits[0], out var from) || !int.TryParse(bits.Length > 1 ? bits[1] : bits[0], out to))
            {
                throw new McpException($"Invalid section '{spec}'. Use all, 2, 1-3 or 1,3.");
            }

            for (var i = from; i <= to; i++)
            {
                result.Add(i >= 1 && i <= all.Count ? all[i - 1] : throw new McpException($"Section {i} does not exist; the document has {all.Count}."));
            }
        }

        return result;
    }

    private static (double Width, double Height) Paper(string paper)
    {
        if (Papers.TryGetValue(paper.Trim(), out var size))
        {
            return size;
        }

        var parts = paper.ToLowerInvariant().Split(['x', '×', '*'], StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 2)
        {
            return (Markdown.MdAttrs.Points(parts[0]), Markdown.MdAttrs.Points(parts[1]));
        }

        throw new McpException($"Unknown paper '{paper}'. Use {string.Join(", ", Papers.Keys)} or \"21cm x 29.7cm\".");
    }

    private static void Set(JsonElement? value, Action<float> apply)
    {
        if (Units.Points(value) is { } points)
        {
            apply((float)points);
        }
    }

    internal static Word.WdPageNumberStyle PageNumberStyle(string format) => format.Trim() switch
    {
        "1" or "arabic" => Word.WdPageNumberStyle.wdPageNumberStyleArabic,
        "i" => Word.WdPageNumberStyle.wdPageNumberStyleLowercaseRoman,
        "I" => Word.WdPageNumberStyle.wdPageNumberStyleUppercaseRoman,
        "a" => Word.WdPageNumberStyle.wdPageNumberStyleLowercaseLetter,
        "A" => Word.WdPageNumberStyle.wdPageNumberStyleUppercaseLetter,
        "一" or "chinese" => Word.WdPageNumberStyle.wdPageNumberStyleSimpChinNum1,
        "壹" => Word.WdPageNumberStyle.wdPageNumberStyleSimpChinNum2,
        "①" => Word.WdPageNumberStyle.wdPageNumberStyleNumberInCircle,
        "-1-" or "- 1 -" => Word.WdPageNumberStyle.wdPageNumberStyleNumberInDash,
        "１" => Word.WdPageNumberStyle.wdPageNumberStyleArabicFullWidth,
        _ => throw new McpException($"Invalid page number format '{format}'. Use 1, i, I, a, A, 一, 壹, ①, -1-."),
    };

    private static string Describe(Word.Section s)
    {
        var ps = s.PageSetup;
        var text = new StringBuilder($"Section {s.Index}: ");
        var w = ps.PageWidth;
        var h = ps.PageHeight;
        var paper = Papers.FirstOrDefault(p => Math.Abs(p.Value.Width - Math.Min(w, h)) < 2 && Math.Abs(p.Value.Height - Math.Max(w, h)) < 2).Key;
        text.Append(CultureInfo.InvariantCulture, $"{paper ?? $"{Cm(w)}×{Cm(h)}cm"} {(w > h ? "landscape" : "portrait")}, ");
        text.Append(CultureInfo.InvariantCulture, $"margins {Cm(ps.TopMargin)}/{Cm(ps.BottomMargin)}/{Cm(ps.LeftMargin)}/{Cm(ps.RightMargin)}cm (top/bottom/left/right)");
        if (ps.Gutter > 0)
        {
            text.Append(CultureInfo.InvariantCulture, $", gutter {Cm(ps.Gutter)}cm");
        }

        if (ps.TextColumns.Count > 1)
        {
            text.Append(CultureInfo.InvariantCulture, $", {ps.TextColumns.Count} columns");
        }

        if (ps.DifferentFirstPageHeaderFooter == -1)
        {
            text.Append(", different first page");
        }

        if (ps.OddAndEvenPagesHeaderFooter == -1)
        {
            text.Append(", different odd/even");
        }

        if (ps.LineNumbering.Active == -1)
        {
            text.Append(", line numbers");
        }

        if (ps.VerticalAlignment != Word.WdVerticalAlignment.wdAlignVerticalTop)
        {
            text.Append(", text vertically " + ps.VerticalAlignment switch
            {
                Word.WdVerticalAlignment.wdAlignVerticalCenter => "centered",
                Word.WdVerticalAlignment.wdAlignVerticalBottom => "at the bottom",
                _ => "justified",
            });
        }

        text.Append(CultureInfo.InvariantCulture, $"; text area {Cm(w - ps.LeftMargin - ps.RightMargin - ps.Gutter)}cm wide.");
        return text.ToString();
    }

    private static string Cm(double points) => Math.Round(points / 28.3465, 2).ToString(CultureInfo.InvariantCulture);
}
