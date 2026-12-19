using System.Text.Json;
using ModelContextProtocol.Server;
using WordMcp.Charts;

namespace WordMcp.Tools;

/// <summary>图片、图表、形状、文本框：大小、环绕、位置、替代文字、边框、删除，以及新建形状和文本框。</summary>
[McpServerToolType]
public sealed class ObjectTools(WordSession word)
{
    private const string ObjectSyntax = "image:N (Nth picture, as numbered in read_document), chart:N, shape:<name> (floating shape or text box, " +
        "names from get_outline / read_document), shape:N (Nth floating shape)";

    private const string WrapHelp = "inline (in the text line) | square | tight | through | topBottom | behind | front";

    [McpServerTool(Name = "update_object")]
    [Description("Change a picture, chart, shape or text box: size, text wrapping (inline ↔ floating), position, alignment, rotation, outline, " +
        "alternative text, or delete it. Lengths: " + Units.LengthHelp + "; width also takes \"50%\" of the text width.")]
    public Task<string> UpdateObject(
        [Description(ObjectSyntax)] string target,
        [Description("Width (keeps the aspect ratio unless height is also given).")] JsonElement? width = null,
        [Description("Height.")] JsonElement? height = null,
        [Description("Text wrapping: " + WrapHelp)] string? wrap = null,
        [Description("Horizontal alignment: left | center | right (inline: aligns its paragraph; floating: relative to the margins).")] string? align = null,
        [Description("Floating: distance from the left of the margin area (or page with relativeTo=page).")] JsonElement? left = null,
        [Description("Floating: distance from the top of the paragraph (or margin/page with relativeTo).")] JsonElement? top = null,
        [Description("Floating position reference: margin | page | paragraph (vertical) / column.")] string? relativeTo = null,
        [Description("Rotation in degrees (floating objects).")] double? rotation = null,
        [Description("Outline color, or 'none'.")] string? outline = null,
        [Description("Outline width in points.")] double? outlineWidth = null,
        [Description("Alternative text (accessibility).")] string? altText = null,
        [Description("Delete the object.")] bool delete = false,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var (inline, floating, label) = Resolve(d, target);
            if (delete)
            {
                if (inline != null)
                {
                    inline.Delete();
                }
                else
                {
                    floating!.Delete();
                }

                return $"Deleted {label}.";
            }

            var done = new List<string>();
            if (wrap != null)
            {
                var type = Wrap(wrap);
                if (type == Word.WdWrapType.wdWrapInline)
                {
                    if (floating != null)
                    {
                        inline = floating.ConvertToInlineShape();
                        floating = null;
                    }
                }
                else
                {
                    if (inline != null)
                    {
                        floating = inline.ConvertToShape();
                        inline = null;
                    }

                    floating!.WrapFormat.Type = type;
                    if (type is Word.WdWrapType.wdWrapBehind or Word.WdWrapType.wdWrapFront)
                    {
                        floating.WrapFormat.AllowOverlap = -1;
                    }
                }

                done.Add($"wrap {wrap}");
            }

            var textWidth = ContentInserter.TextWidth(inline?.Range ?? floating!.Anchor);
            var w = Length(width, textWidth);
            var h = Length(height, textWidth);
            if (w != null || h != null)
            {
                if (inline != null)
                {
                    var ratio = inline.Height / Math.Max(inline.Width, 1);
                    inline.LockAspectRatio = MsoTriState.msoFalse;
                    inline.Width = (float)(w ?? h!.Value / ratio);
                    inline.Height = (float)(h ?? w!.Value * ratio);
                }
                else
                {
                    var ratio = floating!.Height / Math.Max(floating.Width, 1);
                    floating.LockAspectRatio = MsoTriState.msoFalse;
                    floating.Width = (float)(w ?? h!.Value / ratio);
                    floating.Height = (float)(h ?? w!.Value * ratio);
                }

                done.Add("size");
            }

            if (align != null)
            {
                if (inline != null)
                {
                    inline.Range.ParagraphFormat.Alignment = Units.Alignment(align);
                }
                else
                {
                    floating!.RelativeHorizontalPosition = Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionMargin;
                    floating.Left = align.Trim().ToLowerInvariant() switch
                    {
                        "left" => (float)Word.WdShapePosition.wdShapeLeft,
                        "right" => (float)Word.WdShapePosition.wdShapeRight,
                        "center" or "centre" => (float)Word.WdShapePosition.wdShapeCenter,
                        _ => throw new McpException($"Invalid align '{align}'. Use left, center or right."),
                    };
                }

                done.Add($"aligned {align}");
            }

            if (floating != null && (left != null || top != null || relativeTo != null))
            {
                var reference = relativeTo?.Trim().ToLowerInvariant();
                if (reference != null)
                {
                    floating.RelativeHorizontalPosition = reference switch
                    {
                        "page" => Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage,
                        "column" or "paragraph" => Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionColumn,
                        _ => Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionMargin,
                    };
                    floating.RelativeVerticalPosition = reference switch
                    {
                        "page" => Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage,
                        "paragraph" or "column" => Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph,
                        _ => Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionMargin,
                    };
                }

                if (Units.Points(left) is { } x)
                {
                    floating.Left = (float)x;
                }

                if (Units.Points(top) is { } y)
                {
                    floating.Top = (float)y;
                }

                done.Add("position");
            }
            else if (inline != null && (left != null || top != null))
            {
                done.Add("(left/top apply to floating objects only; set wrap first)");
            }

            if (rotation is { } angle)
            {
                if (floating != null)
                {
                    floating.Rotation = (float)angle;
                    done.Add("rotation");
                }
                else
                {
                    done.Add("(rotation applies to floating objects only)");
                }
            }

            if (outline != null || outlineWidth != null)
            {
                var line = inline != null ? inline.Line : floating!.Line;
                if (outline?.Trim().ToLowerInvariant() == "none")
                {
                    line.Visible = MsoTriState.msoFalse;
                }
                else
                {
                    line.Visible = MsoTriState.msoTrue;
                    if (outline != null)
                    {
                        line.ForeColor.RGB = Units.Bgr(outline);
                    }

                    if (outlineWidth is { } lw)
                    {
                        line.Weight = (float)lw;
                    }
                }

                done.Add("outline");
            }

            if (altText != null)
            {
                if (inline != null)
                {
                    inline.AlternativeText = altText;
                }
                else
                {
                    floating!.AlternativeText = altText;
                }

                done.Add("alt text");
            }

            Wd.Reveal(inline?.Range ?? floating!.Anchor);
            var size = inline != null ? $"{Wd.Round(inline.Width)}×{Wd.Round(inline.Height)}pt inline" : $"{Wd.Round(floating!.Width)}×{Wd.Round(floating.Height)}pt floating \"{floating.Name}\"";
            return done.Count == 0 ? $"{label}: {size}. Nothing to change." : $"{label}: {string.Join(", ", done)}. Now {size}.";
        }, cancellationToken, undo: "update object");

    [McpServerTool(Name = "add_shape")]
    [Description("Add a floating shape or text box anchored to a paragraph: textbox, rectangle, roundedRectangle, ellipse, triangle, diamond, rightArrow, leftArrow, " +
        "upArrow, downArrow, pentagon, chevron, star5, callout, line. Text inside is plain text (use font/size/color/bold/align). " +
        "Positions are relative to the margins unless relativeTo is page or paragraph.")]
    public Task<string> AddShape(
        [Description("Shape type (see description).")] string type = "textbox",
        [Description("Text inside the shape.")] string? text = null,
        [Description("Anchor paragraph: " + Params.Location)] string at = "selection",
        [Description("Left position, or left | center | right.")] JsonElement? left = null,
        [Description("Top position (from the anchor paragraph unless relativeTo says otherwise).")] JsonElement? top = null,
        [Description("Width (default 150pt).")] JsonElement? width = null,
        [Description("Height (default 60pt).")] JsonElement? height = null,
        [Description("margin | page | paragraph")] string relativeTo = "paragraph",
        [Description("Fill color, or 'none'.")] string? fill = null,
        [Description("Outline color, or 'none'.")] string? outline = null,
        [Description("Outline width in points.")] double? outlineWidth = null,
        [Description("Text wrapping: square | tight | topBottom | behind | front (default square).")] string wrap = "square",
        [Description("Font size.")] double? fontSize = null,
        [Description("Font name.")] string? font = null,
        [Description("Text color.")] string? color = null,
        [Description("Bold text.")] bool? bold = null,
        [Description("Text alignment: left | center | right.")] string? textAlign = null,
        [Description("Shape name (for shape:<name> later).")] string? name = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var anchor = new Locator(d).Resolve(at).Range.Paragraphs[1].Range;
            var textWidth = ContentInserter.TextWidth(anchor);
            var w = (float)(Length(width, textWidth) ?? 150);
            var h = (float)(Length(height, textWidth) ?? 60);
            Word.Shape shape;
            var kind = type.Trim().ToLowerInvariant();
            if (kind is "textbox" or "text")
            {
                shape = d.Shapes.AddTextbox(Microsoft.Office.Core.MsoTextOrientation.msoTextOrientationHorizontal, 0, 0, w, h, anchor);
            }
            else if (kind == "line")
            {
                shape = d.Shapes.AddLine(0, 0, w, 0, anchor);
            }
            else
            {
                shape = d.Shapes.AddShape((int)AutoShape(kind), 0, 0, w, h, anchor);
            }

            if (name != null)
            {
                shape.Name = name;
            }

            shape.WrapFormat.Type = Wrap(wrap) is var wt && wt == Word.WdWrapType.wdWrapInline ? Word.WdWrapType.wdWrapSquare : wt;
            var reference = relativeTo.Trim().ToLowerInvariant();
            shape.RelativeHorizontalPosition = reference == "page"
                ? Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage
                : Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionMargin;
            shape.RelativeVerticalPosition = reference switch
            {
                "page" => Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage,
                "margin" => Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionMargin,
                _ => Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph,
            };
            if (left is { ValueKind: JsonValueKind.String } named && named.GetString()!.Trim().ToLowerInvariant() is "left" or "center" or "right" or "centre")
            {
                shape.Left = named.GetString()!.Trim().ToLowerInvariant() switch
                {
                    "left" => (float)Word.WdShapePosition.wdShapeLeft,
                    "right" => (float)Word.WdShapePosition.wdShapeRight,
                    _ => (float)Word.WdShapePosition.wdShapeCenter,
                };
            }
            else
            {
                shape.Left = (float)(Units.Points(left) ?? 0);
            }

            shape.Top = (float)(Units.Points(top) ?? 0);

            if (fill != null)
            {
                if (fill.Trim().Equals("none", StringComparison.OrdinalIgnoreCase))
                {
                    shape.Fill.Visible = MsoTriState.msoFalse;
                }
                else
                {
                    shape.Fill.Visible = MsoTriState.msoTrue;
                    shape.Fill.Solid();
                    shape.Fill.ForeColor.RGB = Units.Bgr(fill);
                }
            }

            if (outline != null)
            {
                if (outline.Trim().Equals("none", StringComparison.OrdinalIgnoreCase))
                {
                    shape.Line.Visible = MsoTriState.msoFalse;
                }
                else
                {
                    shape.Line.Visible = MsoTriState.msoTrue;
                    shape.Line.ForeColor.RGB = Units.Bgr(outline);
                }
            }

            if (outlineWidth is { } lw)
            {
                shape.Line.Weight = (float)lw;
            }

            if (text != null && kind != "line")
            {
                var range = shape.TextFrame.TextRange;
                range.Text = text.Replace("\r\n", "\r").Replace('\n', '\r');
                range = shape.TextFrame.TextRange;
                if (fontSize is { } size)
                {
                    range.Font.Size = (float)size;
                }

                if (font != null)
                {
                    range.Font.Name = font;
                    range.Font.NameFarEast = font;
                }

                if (color != null)
                {
                    Units.SetFontColor(range.Font, color);
                }
                else if (fill != null && !fill.Trim().Equals("none", StringComparison.OrdinalIgnoreCase))
                {
                    // 形状默认是白字：浅色填充上看不清，按填充的亮度选黑字或白字
                    var bgr = Units.Bgr(fill);
                    var luminance = 0.299 * (bgr & 0xFF) + 0.587 * ((bgr >> 8) & 0xFF) + 0.114 * ((bgr >> 16) & 0xFF);
                    range.Font.Color = luminance > 150 ? Word.WdColor.wdColorBlack : Word.WdColor.wdColorWhite;
                }
                else if (kind is "textbox" or "text" || fill != null)
                {
                    range.Font.Color = Word.WdColor.wdColorAutomatic;
                }

                if (bold is { } b)
                {
                    range.Font.Bold = b ? 1 : 0;
                }

                if (textAlign != null)
                {
                    range.ParagraphFormat.Alignment = Units.Alignment(textAlign);
                }
            }

            Wd.Reveal(anchor);
            return $"Added {kind} \"{shape.Name}\" ({Wd.Round(shape.Width)}×{Wd.Round(shape.Height)}pt) anchored to p{Wd.ParagraphIndexAt(d, anchor.Start)}; " +
                $"change it with update_object target=shape:{shape.Name}.{Fonts.Note(font)}";
        }, cancellationToken, undo: "add shape");

    private static (Word.InlineShape? Inline, Word.Shape? Floating, string Label) Resolve(Word.Document d, string target)
    {
        var spec = target.Trim();
        var colon = spec.IndexOf(':');
        var kind = colon < 0 ? spec.ToLowerInvariant() : spec[..colon].Trim().ToLowerInvariant();
        var arg = colon < 0 ? "" : spec[(colon + 1)..].Trim().Trim('"');
        switch (kind)
        {
            case "image" or "picture":
                var n = int.TryParse(arg, out var parsed) ? parsed : 0;
                var (picture, floatingPicture, _) = Pictures.Find(d, n);
                return (picture, floatingPicture, $"image {n}");
            case "chart":
                var chart = ChartRef.Find(d, int.TryParse(arg, out var c) ? c : 0);
                return chart.Inline != null ? (chart.Inline, null, $"chart {c}")
                    : chart.Floating != null ? (null, chart.Floating, $"chart {c}")
                    : throw new McpException($"Chart {c} is a modern chart (waterfall, treemap …) that Word's object model cannot reach; resize it with update_chart.");
            case "shape" or "textbox" or "floating":
                if (int.TryParse(arg, out var index))
                {
                    return index >= 1 && index <= d.Shapes.Count
                        ? (null, d.Shapes[index], $"shape {index} \"{d.Shapes[index].Name}\"")
                        : throw new McpException($"Floating shape {index} does not exist; the document has {d.Shapes.Count}.");
                }

                foreach (Word.Shape shape in d.Shapes)
                {
                    if (shape.Name.Equals(arg, StringComparison.OrdinalIgnoreCase))
                    {
                        return (null, shape, $"shape \"{shape.Name}\"");
                    }
                }

                throw new McpException($"No floating shape is named '{arg}'.");
            default:
                throw new McpException($"Invalid target '{target}'. Use {ObjectSyntax}.");
        }
    }

    private static Word.WdWrapType Wrap(string wrap) => wrap.Trim().ToLowerInvariant() switch
    {
        "inline" or "none" or "inlinewithtext" => Word.WdWrapType.wdWrapInline,
        "square" => Word.WdWrapType.wdWrapSquare,
        "tight" => Word.WdWrapType.wdWrapTight,
        "through" => Word.WdWrapType.wdWrapThrough,
        "topbottom" or "top-bottom" => Word.WdWrapType.wdWrapTopBottom,
        "behind" or "behindtext" => Word.WdWrapType.wdWrapBehind,
        "front" or "infront" or "infrontoftext" => Word.WdWrapType.wdWrapFront,
        _ => throw new McpException($"Invalid wrap '{wrap}'. Use {WrapHelp}."),
    };

    private static Microsoft.Office.Core.MsoAutoShapeType AutoShape(string kind) => kind switch
    {
        "rectangle" or "rect" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeRectangle,
        "roundedrectangle" or "roundrect" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeRoundedRectangle,
        "ellipse" or "oval" or "circle" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeOval,
        "triangle" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeIsoscelesTriangle,
        "diamond" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeDiamond,
        "rightarrow" or "arrow" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeRightArrow,
        "leftarrow" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeLeftArrow,
        "uparrow" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeUpArrow,
        "downarrow" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeDownArrow,
        "pentagon" => Microsoft.Office.Core.MsoAutoShapeType.msoShapePentagon,
        "chevron" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeChevron,
        "star" or "star5" => Microsoft.Office.Core.MsoAutoShapeType.msoShape5pointStar,
        "callout" => Microsoft.Office.Core.MsoAutoShapeType.msoShapeRectangularCallout,
        _ => Enum.TryParse<Microsoft.Office.Core.MsoAutoShapeType>("msoShape" + kind, true, out var parsed)
            ? parsed
            : throw new McpException($"Unknown shape type '{kind}'."),
    };

    private static double? Length(JsonElement? value, double textWidth) =>
        value is { ValueKind: JsonValueKind.String } text && text.GetString()!.Trim() is var s && s.EndsWith('%')
            ? textWidth * double.Parse(s[..^1], System.Globalization.CultureInfo.InvariantCulture) / 100
            : Units.Points(value);
}
