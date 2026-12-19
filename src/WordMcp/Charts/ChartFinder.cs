using WordMcp.OpenXml;

namespace WordMcp.Charts;

/// <summary>
/// 第 N 个图表（正文里按文档顺序数，和 read_document 的 [[chart N]] 一致）。
/// 普通的嵌入式图表有 InlineShape；浮动图表有 Shape；新式图表（瀑布图等）Word 的对象模型里看不到，只能通过它所在的段落改 XML。
/// </summary>
internal sealed record ChartRef(int Number, ObjectInfo Info, Word.Range Paragraph, int IndexInParagraph, Word.InlineShape? Inline, Word.Shape? Floating)
{
    public Word.Chart? Chart => Inline?.Chart ?? Floating?.Chart;

    public static int Count(Word.Document document) => Wd.Read(document).Objects.Count(o => o.Kind == "chart");

    public static ChartRef Find(Word.Document document, int number)
    {
        var charts = Wd.Read(document).Objects.Where(o => o.Kind == "chart").ToList();
        if (number < 1 || number > charts.Count)
        {
            throw new McpException(charts.Count == 0 ? "The document has no charts." : $"Chart {number} does not exist; the document has {charts.Count}.");
        }

        var info = charts[number - 1];
        var paragraph = Wd.Paragraph(document, info.Paragraph).Range;

        // 同一段里排在它前面的图表个数（全部的、同类的）
        var inParagraph = charts.Take(number - 1).Count(o => o.Paragraph == info.Paragraph);
        var before = charts.Take(number - 1).Count(o => o.Paragraph == info.Paragraph && o.Floating == info.Floating && o.Modern == info.Modern);
        if (info.Modern)
        {
            return new ChartRef(number, info, paragraph, inParagraph, null, null);
        }

        if (info.Floating)
        {
            var index = 0;
            foreach (Word.Shape shape in document.Shapes)
            {
                if (shape.HasChart == MsoTriState.msoTrue && Wd.Try(() => shape.Anchor.Paragraphs[1].Range.Start) == paragraph.Start && index++ == before)
                {
                    return new ChartRef(number, info, paragraph, inParagraph, null, shape);
                }
            }
        }
        else
        {
            var index = 0;
            foreach (Word.InlineShape shape in paragraph.InlineShapes)
            {
                if (shape.HasChart == MsoTriState.msoTrue && index++ == before)
                {
                    return new ChartRef(number, info, paragraph, inParagraph, shape, null);
                }
            }
        }

        throw new McpException($"Chart {number} could not be found in paragraph {info.Paragraph}.");
    }

    /// <summary>范围里第一个图表的编号（刚插入的图表用）。</summary>
    public static int? NumberAt(Word.Document document, Word.Range range)
    {
        var first = Wd.ParagraphIndexAt(document, range.Start);
        var last = Math.Max(first, Wd.ParagraphIndexAt(document, Math.Max(range.Start, range.End - 1)));
        var charts = Wd.Read(document).Objects.Where(o => o.Kind == "chart").ToList();
        var index = charts.FindIndex(o => o.Paragraph >= first && o.Paragraph <= last);
        return index < 0 ? null : index + 1;
    }
}
