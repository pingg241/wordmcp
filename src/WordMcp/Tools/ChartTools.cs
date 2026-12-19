using System.Runtime.InteropServices;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Server;
using WordMcp.Charts;
using WordMcp.Markdown;
using WordMcp.OpenXml;

namespace WordMcp.Tools;

/// <summary>
/// 图表。新建时按 Word 原生图表的模板合成图表 XML（数据写在缓存里），和正文一样经 InsertXML 插入：不启动 Excel，几百毫秒。
/// 没有嵌入工作簿的图表，用户第一次"编辑数据"时 Word 按缓存重建一份。
/// 改数据时取出图表自己的 XML 只换数据（有工作簿时同步改工作簿里的单元格），再原位换回去，格式保留。
/// 新式图表（瀑布图等）Word 的对象模型里看不到，标题、图例、数值标签也直接写在 XML 里。
/// </summary>
[McpServerToolType]
public sealed class ChartTools(WordSession word)
{
    private const string ComOnlyOptions = "axis titles, gridlines, gap width, axis scale, label format, font size, style and series colors/types";

    [McpServerTool(Name = "add_chart")]
    [Description("Insert a native Word chart (editable in Word, no Excel needed) as its own centered paragraph, optionally with a numbered caption below it. " +
        "Charts are numbered in document order (chart:N), the same numbers read_document shows. Use get_chart / update_chart afterwards; render_pages to look at it.")]
    public Task<string> AddChart(
        [Description("Chart data series.")] SeriesSpec[] series,
        [Description(ChartTypes.Description)] string type = "column",
        [Description("Category labels (x values for scatter; 'A > B' paths for treemap/sunburst).")] string[]? categories = null,
        [Description(Params.Location)] string at = "end",
        [Description("after | before | replace | start | end")] string position = "after",
        [Description("Chart title (none when omitted).")] string? title = null,
        [Description("Width: points, \"12cm\" or \"80%\" of the text width (default: the text width, at most 15 cm).")] JsonElement? width = null,
        [Description("Height (default 60% of the width; pie/doughnut/treemap/sunburst 75%).")] JsonElement? height = null,
        [Description("bottom | right | top | left | none")] string? legend = null,
        [Description("Show value labels.")] bool? dataLabels = null,
        [Description(ChartOptions.LabelFormatDescription)] string? labelFormat = null,
        [Description(ChartOptions.GridlinesDescription)] bool? gridlines = null,
        [Description(ChartOptions.ValueAxisDescription)] bool? valueAxis = null,
        [Description(ChartOptions.GapWidthDescription)] int? gapWidth = null,
        [Description("Category (x) axis title.")] string? xAxisTitle = null,
        [Description("Value (y) axis title.")] string? yAxisTitle = null,
        [Description("Value axis minimum.")] double? axisMin = null,
        [Description("Value axis maximum.")] double? axisMax = null,
        [Description("Value axis number format, e.g. '0%', '#,##0'.")] string? axisFormat = null,
        [Description("Font size of all chart text (points).")] double? fontSize = null,
        [Description("Chart style number (Word's chart styles gallery, 201–352).")] int? style = null,
        [Description("waterfall: categories drawn as totals (bars from zero), e.g. [\"Start\", \"End\"].")] string[]? totals = null,
        [Description("Caption text below the chart, e.g. \"2024 年各季度销售额\" (numbered automatically: 图 1 …).")] string? caption = null,
        [Description("Caption label: Figure, 图, Chart …")] string captionLabel = "Figure",
        [Description("Alternative text for accessibility.")] string? altText = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            if (series.Length == 0)
            {
                throw new McpException("A chart needs at least one entry in 'series'.");
            }

            var template = ChartTypes.Template(type, out var convertTo) ??
                throw new McpException($"'{type}' charts (surface, stock) cannot be created; pick another type.");
            var data = new ChartContent(categories ?? [], series.ToList());
            var modern = ChartTemplates.IsModern(template);
            var settings = new ChartSettings
            {
                Title = string.IsNullOrEmpty(title) ? null : title,
                Legend = legend,
                DataLabels = dataLabels,
                LabelFormat = labelFormat,
                Gridlines = gridlines,
                ValueAxis = valueAxis,
                GapWidth = gapWidth,
                XAxisTitle = xAxisTitle,
                YAxisTitle = yAxisTitle,
                AxisMin = axisMin,
                AxisMax = axisMax,
                AxisFormat = axisFormat,
                FontSize = fontSize,
                Style = style,
                Series = series,
            };

            XDocument xml;
            var notes = new List<string>();
            if (modern)
            {
                xml = ChartexXml.Create(template, data, totals);
                ChartexXml.SetOptions(xml, title ?? "", legend, dataLabels);
                if (NeedsCom(settings with { Title = null, Legend = null, DataLabels = null }))
                {
                    notes.Add($"Word cannot set {ComOnlyOptions} on {template} charts; they were left at the defaults.");
                }
            }
            else
            {
                xml = ChartXml.Create(template, data);
                PrepareTitle(xml, title);
            }

            var target = new Locator(d).Resolve(at);
            var textWidth = ContentInserter.TextWidth(target.Range);
            var w = Length(width, textWidth) ?? Math.Min(textWidth, 425.2);
            var round = template is "pie" or "doughnut" or "treemap" or "sunburst";
            var h = Length(height, textWidth) ?? Math.Round(w * (round ? 0.75 : 0.6), 1);

            var blocks = new List<MdBlock>
            {
                new MdPara(MdParaKind.Normal, 0, [new MdChart(xml, modern, ChartTemplates.Style(template), ChartTemplates.Colors(template), w, h, altText ?? "")],
                    new MdAttrs([new("keepnext", null)], null, inline: false)),
            };
            if (caption != null)
            {
                blocks.Add(new MdPara(MdParaKind.Caption, 0, MdParser.Inline(caption), MdAttrs.None, captionLabel));
            }

            var paragraphs = d.Paragraphs.Count;
            var result = new ContentInserter(d).Insert(blocks, target, position, "latex", null);
            notes.AddRange(result.Notes);
            var number = ChartRef.NumberAt(d, result.Range) ??
                throw new McpException("Word did not accept the chart (this chart type may need a newer Word).");
            var chart = ChartRef.Find(d, number);
            try
            {
                if (chart.Chart is { } c)
                {
                    if (convertTo is { } convert)
                    {
                        c.ChartType = convert;
                    }

                    if (NeedsCom(settings))
                    {
                        ChartOptions.Apply(c, settings);
                    }
                }
            }
            catch (Exception e) when (e is McpException or COMException or ArgumentException)
            {
                // 碰过图表的 COM 对象后 Word 的撤销记录已经断了，不能靠撤销回滚：自己删掉刚插入的段落
                RemoveInserted(d, result.Range, paragraphs);
                throw WordSession.CleanedUp(e);
            }

            var kind = chart.Chart is { } final ? ChartTypes.Name(final.ChartType) : template;
            return $"Added chart {number} ({kind}, {series.Length} series × {data.PointCount} points, {Wd.Round(w)}×{Wd.Round(h)}pt) " +
                $"at p{result.First}{(result.Last > result.First ? $"–p{result.Last}" : "")}." + (notes.Count > 0 ? " " + string.Join(" ", notes) : "");
        }, cancellationToken, undo: "add chart", timeout: TimeSpan.FromSeconds(120));

    [McpServerTool(Name = "get_chart", ReadOnly = true)]
    [Description("Read a chart: type, title, size, legend, categories and the values of every series.")]
    public Task<string> GetChart(
        [Description("Chart number (chart:N).")] int chart = 1,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var target = ChartRef.Find(d, chart);
            var (package, part, xml) = ChartPart(target);
            var modern = xml.Root!.Name.Namespace == ChartexXml.Cx;
            var data = modern ? ChartexXml.ReadData(xml) : ChartXml.ReadData(xml);
            var c = target.Chart;
            return Json.Serialize(new
            {
                chart,
                type = modern ? ChartexXml.Kind(xml) : ChartTypes.Name(c!.ChartType),
                title = modern ? ChartexXml.Title(xml) : Wd.Try(() => c!.HasTitle ? c.ChartTitle.Text : null),
                paragraph = target.Info.Paragraph,
                floating = target.Info.Floating ? true : (bool?)null,
                width = target.Info.Width,
                height = target.Info.Height,
                legend = modern ? null : Wd.Try(() => c!.HasLegend ? c.Legend.Position.ToString().Replace("xlLegendPosition", "").ToLowerInvariant() : "none"),
                workbook = ChartWorkbook.Find(package, part, xml) != null,
                totals = modern && ChartexXml.Kind(xml) == "waterfall" ? ChartexXml.Totals(xml) : null,
                categories = data.Categories,
                series = data.Series.Select(s => new { name = s.Name, values = s.Values, sizes = s.Sizes }),
            });
        }, cancellationToken);

    [McpServerTool(Name = "update_chart")]
    [Description("Change a chart: data (categories/series; omit either to keep it), type, title, legend, labels, axes, colors, size; delete=true removes it. " +
        "Data changes keep the chart's formatting and update its embedded workbook. Series options (color, type, secondaryAxis) match series by position.")]
    public Task<string> UpdateChart(
        [Description("Chart number (chart:N).")] int chart = 1,
        [Description("Delete the chart.")] bool delete = false,
        [Description("New chart type: " + ChartTypes.Description)] string? type = null,
        [Description("New category labels.")] string[]? categories = null,
        [Description("New series (replaces all series' data; omit to keep the data).")] SeriesSpec[]? series = null,
        [Description("Title; empty string removes it.")] string? title = null,
        [Description("bottom | right | top | left | none")] string? legend = null,
        [Description("Show value labels.")] bool? dataLabels = null,
        [Description(ChartOptions.LabelFormatDescription)] string? labelFormat = null,
        [Description(ChartOptions.GridlinesDescription)] bool? gridlines = null,
        [Description(ChartOptions.ValueAxisDescription)] bool? valueAxis = null,
        [Description(ChartOptions.GapWidthDescription)] int? gapWidth = null,
        [Description("Category axis title; empty removes it.")] string? xAxisTitle = null,
        [Description("Value axis title; empty removes it.")] string? yAxisTitle = null,
        [Description("Value axis minimum.")] double? axisMin = null,
        [Description("Value axis maximum.")] double? axisMax = null,
        [Description("Value axis number format.")] string? axisFormat = null,
        [Description("Font size of all chart text.")] double? fontSize = null,
        [Description("Chart style number (Word's chart styles gallery, 201–352).")] int? style = null,
        [Description("Width: points, \"12cm\" or \"80%\".")] JsonElement? width = null,
        [Description("Height: points or \"8cm\".")] JsonElement? height = null,
        [Description("waterfall: categories drawn as totals.")] string[]? totals = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var target = ChartRef.Find(d, chart);
            var modern = target.Info.Modern;
            if (delete)
            {
                DeleteChart(target);
                return $"Deleted chart {chart}.";
            }

            string? newTemplate = null;
            Microsoft.Office.Core.XlChartType? convertTo = null;
            if (type != null)
            {
                newTemplate = ChartTypes.Template(type, out convertTo) ?? throw new McpException($"Cannot change a chart to '{type}'.");
            }

            var settings = new ChartSettings
            {
                Title = title,
                Legend = legend,
                DataLabels = dataLabels,
                LabelFormat = labelFormat,
                Gridlines = gridlines,
                ValueAxis = valueAxis,
                GapWidth = gapWidth,
                XAxisTitle = xAxisTitle,
                YAxisTitle = yAxisTitle,
                AxisMin = axisMin,
                AxisMax = axisMax,
                AxisFormat = axisFormat,
                FontSize = fontSize,
                Style = style,
                Series = series,
            };

            var done = new List<string>();
            var textWidth = ContentInserter.TextWidth(target.Paragraph);
            var newWidth = Length(width, textWidth);
            var newHeight = Length(height, textWidth);
            var switchFamily = newTemplate != null && (ChartTemplates.IsModern(newTemplate) || modern);
            var modernOptions = modern && !switchFamily && (title != null || legend != null || dataLabels != null || newWidth != null || newHeight != null);
            if (categories != null || series != null || totals != null || switchFamily || modernOptions)
            {
                target = Rewrite(d, target, newTemplate, categories, series, totals, modernOptions ? settings : null, newWidth, newHeight, done);
                modern = target.Info.Modern;
                if (modern)
                {
                    newWidth = newHeight = null;
                }
            }

            if (target.Chart is { } c)
            {
                if (newTemplate != null && !switchFamily)
                {
                    c.ChartType = convertTo ?? ChartTypes.Resolve(newTemplate);
                    done.Add($"type {type}");
                }

                if (NeedsCom(settings))
                {
                    ChartOptions.Apply(c, settings);
                    done.Add("options");
                }
            }
            else if (NeedsCom(settings with { Title = null, Legend = null, DataLabels = null }))
            {
                done.Add($"(Word cannot set {ComOnlyOptions} on this kind of chart)");
            }

            if (newWidth != null || newHeight != null)
            {
                Resize(target, newWidth, newHeight);
                done.Add("size");
            }

            Wd.Reveal(target.Inline?.Range ?? target.Paragraph);
            return done.Count == 0 ? "Nothing to change." : $"Chart {chart}: {string.Join(", ", done)}.";
        }, cancellationToken, undo: "update chart", timeout: TimeSpan.FromSeconds(120));

    /// <summary>
    /// 改图表的 XML：换数据（有工作簿时同步改工作簿），新式图表的选项和大小，或者普通图表和新式图表互换（按新类型的模板重新生成，数据沿用）。
    /// 嵌入式的普通图表原位替换那一个字符；浮动图表和新式图表替换它所在的整段。
    /// </summary>
    private static ChartRef Rewrite(Word.Document d, ChartRef target, string? newTemplate, string[]? categories, SeriesSpec[]? series, string[]? totals,
        ChartSettings? modernOptions, double? width, double? height, List<string> done)
    {
        var (package, part, xml) = ChartPart(target);
        var modern = xml.Root!.Name.Namespace == ChartexXml.Cx;
        var current = modern ? ChartexXml.ReadData(xml) : ChartXml.ReadData(xml);
        var workbook = ChartWorkbook.Find(package, part, xml);
        var inserter = new ContentInserter(d);

        if (newTemplate != null && (ChartTemplates.IsModern(newTemplate) || modern))
        {
            var data = new ChartContent(categories ?? current.Categories, series?.ToList() ?? current.Series);
            var newModern = ChartTemplates.IsModern(newTemplate);
            var replacement = newModern ? ChartexXml.Create(newTemplate, data, totals) : ChartXml.Create(newTemplate, data);
            var oldTitle = modern ? ChartexXml.Title(xml) : Wd.Try(() => target.Chart!.HasTitle ? target.Chart.ChartTitle.Text : null);
            if (newModern)
            {
                ChartexXml.SetOptions(replacement, modernOptions?.Title ?? oldTitle ?? "", modernOptions?.Legend, modernOptions?.DataLabels);
            }
            else
            {
                PrepareTitle(replacement, oldTitle);
            }

            var content = new MdChart(replacement, newModern, ChartTemplates.Style(newTemplate), ChartTemplates.Colors(newTemplate),
                width ?? target.Info.Width ?? 425, height ?? target.Info.Height ?? 255, target.Info.Description ?? "");
            Word.Range inserted;
            if (target.Inline != null)
            {
                inserted = inserter.Insert([new MdPara(MdParaKind.Normal, 0, [content], MdAttrs.None)], new Target(target.Inline.Range, false, "chart"), "replace", "latex", null).Range;
            }
            else
            {
                var attrs = new MdAttrs([new("align", "center"), new("keepnext", null)], null, inline: false);
                inserted = inserter.Insert([new MdPara(MdParaKind.Normal, 0, [content], attrs)], new Target(target.Paragraph, true, "chart"), "replace", "latex", null).Range;
            }

            done.Add($"rebuilt as {newTemplate}" + (workbook != null ? " (its embedded workbook was dropped; Word rebuilds one from the chart on Edit Data)" : ""));
            var rebuilt = ChartRef.Find(d, target.Number);
            if (!newModern && oldTitle != null && rebuilt.Chart is { } c)
            {
                ChartOptions.SetTitle(c, oldTitle);
            }

            return rebuilt;
        }

        var before = new XDocument(xml);
        if (categories != null || series != null || totals != null)
        {
            if (modern)
            {
                ChartexXml.SetData(xml, new ChartContent(categories ?? current.Categories, series?.ToList() ?? current.Series), totals, workbook != null);
            }
            else
            {
                var colors = package.Relationships(part).FirstOrDefault(r => r.Type == Ns.ChartColorsRel) is { } rel && package.Xml(rel.Target) is { } colorsXml
                    ? Palette.Parse(System.Text.Encoding.UTF8.GetBytes(colorsXml.ToString()))
                    : Palette.Parse(ChartTemplates.Colors("column"));
                ChartXml.SetData(xml, categories, series, colors, workbook != null);
            }

            if (workbook != null && package.Binary(workbook) is { } bytes)
            {
                if (ChartWorkbook.Patch(bytes, before, xml, out var problem) is { } patched)
                {
                    package.AddBinary(workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", patched);
                    done.Add("data (and its workbook)");
                }
                else
                {
                    // 改不了工作簿时不留一份和图表对不上的数据：去掉工作簿，Word 下次编辑数据时按图表重建
                    xml.Root!.Elements().Where(e => e.Name.LocalName == "externalData").Remove();
                    xml.Root!.Descendants(ChartexXml.Cx + "externalData").Remove();
                    package.Remove(workbook);
                    done.Add($"data (embedded workbook dropped: {problem})");
                }
            }
            else
            {
                done.Add("data");
            }
        }

        if (modernOptions != null)
        {
            ChartexXml.SetOptions(xml, modernOptions.Title, modernOptions.Legend, modernOptions.DataLabels);
            if (modernOptions.Title != null || modernOptions.Legend != null || modernOptions.DataLabels != null)
            {
                done.Add("options");
            }
        }

        if (modern && (width != null || height != null))
        {
            SetExtent(package, target.IndexInParagraph, width, height);
            done.Add("size");
        }

        if (WholeParagraph(target))
        {
            inserter.ReplaceParagraphs(target.Paragraph, package.ToXml());
        }
        else
        {
            inserter.ReplaceInline(target.Inline!.Range, package.ToXml());
        }

        return ChartRef.Find(d, target.Number);
    }

    /// <summary>
    /// 换回去时替换的范围：通常是图表所在的整段（含段落标记，段落格式、同段的其他内容都原样保留）；
    /// 表格里的嵌入式图表只换它自己那个字符，免得动到单元格结束标记。
    /// </summary>
    private static bool WholeParagraph(ChartRef target) =>
        target.Inline == null || Wd.Try(() => target.Paragraph.Information[Word.WdInformation.wdWithInTable]) is not true;

    /// <summary>图表所在的包、图表部件名和图表 XML（包里的那份，改它就是改包）。</summary>
    private static (FlatOpc Package, string Part, XDocument Xml) ChartPart(ChartRef target)
    {
        var whole = WholeParagraph(target);
        var package = FlatOpc.Parse(whole ? target.Paragraph.WordOpenXML : target.Inline!.Range.WordOpenXML);
        var index = whole ? target.IndexInParagraph : 0;
        var reference = Charts(package).ElementAtOrDefault(index) ?? throw new McpException("Could not read the chart's data.");
        var id = (string?)reference.Attribute(Ns.R + "id");
        var relation = id == null ? null : package.RelationshipById(FlatOpc.DocumentPart, id);
        var xml = relation == null ? null : package.Xml(relation.Target);
        return xml == null ? throw new McpException("Could not read the chart's data.") : (package, relation!.Target, xml);
    }

    // 包里正文的图表引用（c:chart / cx:chart），按文档顺序
    private static IEnumerable<XElement> Charts(FlatOpc package) =>
        package.Xml(FlatOpc.DocumentPart)?.Descendants().Where(e => e.Name == Ns.C + "chart" || e.Name == Ns.Cx + "chart") ?? [];

    /// <summary>新式图表改大小：改它的 wp:extent。</summary>
    private static void SetExtent(FlatOpc package, int index, double? width, double? height)
    {
        var inline = Charts(package).ElementAtOrDefault(index)?.Ancestors(Ns.Wp + "inline").FirstOrDefault()
            ?? Charts(package).ElementAtOrDefault(index)?.Ancestors(Ns.Wp + "anchor").FirstOrDefault();
        var extent = inline?.Element(Ns.Wp + "extent");
        if (extent == null)
        {
            return;
        }

        var cx = (double)extent.Attribute("cx")!;
        var cy = (double)extent.Attribute("cy")!;
        var newCx = width is { } w ? w * 12700 : cx;
        var newCy = height is { } h ? h * 12700 : width != null ? cy * newCx / cx : cy;
        extent.SetAttributeValue("cx", (long)newCx);
        extent.SetAttributeValue("cy", (long)newCy);
    }

    private static void Resize(ChartRef target, double? width, double? height)
    {
        if (target.Inline is { } inline)
        {
            var ratio = inline.Height / inline.Width;
            inline.LockAspectRatio = MsoTriState.msoFalse;
            if (width is { } w)
            {
                inline.Width = (float)w;
                inline.Height = (float)(height ?? w * ratio);
            }
            else if (height is { } h)
            {
                inline.Height = (float)h;
            }
        }
        else if (target.Floating is { } shape)
        {
            var ratio = shape.Height / shape.Width;
            shape.LockAspectRatio = MsoTriState.msoFalse;
            if (width is { } w)
            {
                shape.Width = (float)w;
                shape.Height = (float)(height ?? w * ratio);
            }
            else if (height is { } h)
            {
                shape.Height = (float)h;
            }
        }
    }

    private static void DeleteChart(ChartRef target)
    {
        if (target.Inline != null)
        {
            target.Inline.Delete();
        }
        else if (target.Floating != null)
        {
            target.Floating.Delete();
        }
        else if (Wd.CleanText(target.Paragraph.Text).Trim().Length == 0)
        {
            // 新式图表在对象模型里没有对应的对象：它独占一段时连段删掉
            target.Paragraph.Delete();
        }
        else
        {
            throw new McpException("This chart shares its paragraph with text; delete it in Word, or delete the whole paragraph with delete_content.");
        }
    }

    /// <summary>去掉模板里没有文字的标题；要标题时留着它，文字由 COM 设置（沿用模板的标题格式）。</summary>
    private static void PrepareTitle(XDocument chart, string? title)
    {
        var element = chart.Root!.Element(ChartXml.C + "chart");
        if (string.IsNullOrEmpty(title))
        {
            element?.Element(ChartXml.C + "title")?.Remove();
            element?.Element(ChartXml.C + "autoTitleDeleted")?.SetAttributeValue("val", 1);
        }
    }

    /// <summary>删掉 add_chart 刚插入的段落（图表和图题）；插入时新加的段落数多出来（比如原来末尾的空段落被占用后又补了一个）就把多的空段落也删掉。</summary>
    private static void RemoveInserted(Word.Document d, Word.Range inserted, int paragraphsBefore)
    {
        var start = inserted.Start;
        inserted.Delete();
        if (d.Paragraphs.Count > paragraphsBefore && d.Range(start, start).Paragraphs.First.Range is { } empty && empty.Text == "\r" &&
            empty.End < d.Content.End)
        {
            empty.Delete();
        }
    }

    private static bool NeedsCom(ChartSettings s) =>
        s.Title != null || s.Legend != null || s.DataLabels != null || s.LabelFormat != null || s.Gridlines != null || s.ValueAxis != null ||
        s.GapWidth != null || s.XAxisTitle != null || s.YAxisTitle != null || s.AxisMin != null || s.AxisMax != null || s.AxisFormat != null ||
        s.FontSize != null || s.Style != null || s.Series?.Any(x => x.Type != null || x.SecondaryAxis != null || x.Color != null || x.PointColors != null) == true;

    /// <summary>长度：磅、带单位的字符串，或版心宽度的百分比。</summary>
    private static double? Length(JsonElement? value, double textWidth) =>
        value is { ValueKind: JsonValueKind.String } text && text.GetString()!.Trim() is var s && s.EndsWith('%')
            ? textWidth * double.Parse(s[..^1], System.Globalization.CultureInfo.InvariantCulture) / 100
            : Units.Points(value);
}
