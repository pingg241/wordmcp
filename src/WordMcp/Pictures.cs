using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>
/// 第 N 张图片：按文档顺序只数图片（和 read_document 的 [[image N]] 一致），嵌入式和浮动的都算。
/// 嵌入式图片按 read_document 记下的 InlineShapes 序号取，浮动图片按名称取。
/// </summary>
internal static class Pictures
{
    public static (Word.InlineShape? Inline, Word.Shape? Floating, ObjectInfo Info) Find(Word.Document document, int number)
    {
        var images = Wd.Read(document).Objects.Where(o => o.Kind == "image").ToList();
        if (number < 1 || number > images.Count)
        {
            throw new McpException(images.Count == 0 ? "The document has no pictures." : $"Picture {number} does not exist; the document has {images.Count}.");
        }

        var info = images[number - 1];
        if (!info.Floating && info.Inline is { } index && index <= document.InlineShapes.Count)
        {
            var shape = document.InlineShapes[index];
            if (shape.Type is Word.WdInlineShapeType.wdInlineShapePicture or Word.WdInlineShapeType.wdInlineShapeLinkedPicture)
            {
                return (shape, null, info);
            }
        }

        if (info.Floating)
        {
            // 同名的浮动图片按顺序对应
            var sameName = images.Take(number - 1).Count(o => o.Floating && o.Name == info.Name);
            var seen = 0;
            foreach (Word.Shape shape in document.Shapes)
            {
                if (shape.Name == info.Name && seen++ == sameName)
                {
                    return (null, shape, info);
                }
            }
        }

        // 序号对不上时（文档里有 Word 不计入 InlineShapes 的对象）按段落找
        var paragraph = Wd.Paragraph(document, info.Paragraph).Range;
        foreach (Word.InlineShape shape in paragraph.InlineShapes)
        {
            if (shape.Type is Word.WdInlineShapeType.wdInlineShapePicture or Word.WdInlineShapeType.wdInlineShapeLinkedPicture)
            {
                return (shape, null, info);
            }
        }

        throw new McpException($"Picture {number} could not be found in paragraph {info.Paragraph}.");
    }
}
