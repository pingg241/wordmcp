using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;
using WordMcp.Markdown;
using WordMcp.OpenXml;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class TableTools(WordSession word)
{
    public sealed record CellText(
        [property: Description("1-based row.")] int Row,
        [property: Description("1-based column.")] int Column,
        [property: Description("New content; markdown inline formatting allowed (**bold**, [x]{color=red}, $math$); several lines become several paragraphs.")] string Text);

    [McpServerTool(Name = "add_table")]
    [Description("Insert a table from a 2-D array of cell texts (inline markdown allowed in cells). Cell text \"<\" merges into the cell on its left, \"^\" into the cell above. " +
        "Default look: Table Grid (all borders 0.5pt), no header row. For a data table with a title row pass header=1 (bold, lightly shaded, repeats on each page). " +
        "Forms and layout tables: borders=\"none\". Two tables need a paragraph between them or Word joins them. " +
        "Diagonal corner header (斜线表头): afterwards update_table diagonalHeader=\"星期/节次\".")]
    public Task<string> AddTable(
        [Description("Rows of cells, first row is the header when header>0.")] string[][] rows,
        [Description(Params.Location)] string at = "end",
        [Description("after | before | replace | start | end")] string position = "after",
        [Description("Number of header rows (bold, shaded, repeat on each page); 0 = none.")] int header = 0,
        [Description("Table borders. " + BorderSpec.Help)] string? borders = null,
        [Description("Minimum height of every row (points).")] double? rowHeight = null,
        [Description("Vertical alignment in every cell: top | center | bottom.")] string? verticalAlign = null,
        [Description("Table style, e.g. Table Grid, Grid Table 4 Accent 1, List Table 3 Accent 5, Plain Table 2.")] string? style = null,
        [Description("Column widths: percentages like [\"30%\",\"70%\"] or points.")] string[]? widths = null,
        [Description("Table width: \"100%\" (default), \"60%\" or points; or \"auto\" to fit contents.")] string? width = null,
        [Description("Per-column alignment: left | center | right (one entry per column).")] string[]? columnAlign = null,
        [Description("Table alignment on the page: left | center | right.")] string? align = null,
        [Description("Caption shown above the table, e.g. \"表 1 销售数据\" → use label=表 and caption=销售数据.")] string? caption = null,
        [Description("Caption label (Table, 表 …).")] string captionLabel = "Table",
        [Description("Font size for the whole table (points).")] double? fontSize = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            if (rows.Length == 0)
            {
                throw new McpException("rows is empty.");
            }

            var attrs = new List<KeyValuePair<string, string?>> { new("header", header.ToString(CultureInfo.InvariantCulture)) };
            if (style != null)
            {
                attrs.Add(new("style", style));
            }

            if (borders != null)
            {
                BorderSpec.Parse(borders);
                attrs.Add(new("borders", borders));
            }

            if (rowHeight is { } height)
            {
                attrs.Add(new("rowheight", height.ToString(CultureInfo.InvariantCulture)));
            }

            if (verticalAlign != null)
            {
                attrs.Add(new("valign", verticalAlign.ToLowerInvariant()));
            }

            if (widths != null)
            {
                attrs.Add(new("widths", string.Join(',', widths)));
            }

            if (width is "auto")
            {
                attrs.Add(new("autofit", null));
            }
            else if (width != null)
            {
                attrs.Add(new("width", width));
            }

            if (align != null)
            {
                attrs.Add(new("align", align));
            }

            if (fontSize is { } size)
            {
                attrs.Add(new("size", size.ToString(CultureInfo.InvariantCulture)));
            }

            var cells = rows.Select(r => r.Select(text => text switch
            {
                "<" => new MdCell([], MergeLeft: true, MergeUp: false),
                "^" => new MdCell([], MergeLeft: false, MergeUp: true),
                _ => new MdCell((text ?? "").Replace("\r\n", "\n").Split('\n').Select(MdParser.Inline).ToList(), false, false),
            }).ToList()).ToList();
            var aligns = Enumerable.Range(0, cells.Max(r => r.Count)).Select(i => columnAlign != null && i < columnAlign.Length ? columnAlign[i] : null).ToList();
            var blocks = new List<MdBlock>();
            if (caption != null)
            {
                blocks.Add(new MdPara(MdParaKind.Caption, 0, MdParser.Inline(caption), MdAttrs.None, captionLabel));
            }

            blocks.Add(new MdTable(cells, aligns, new MdAttrs(attrs, null, inline: false)));
            var target = new Locator(d).Resolve(at);
            var result = new ContentInserter(d).Insert(blocks, target, position, "latex", null);
            var number = TableNumberAt(d, result.Range.End - 1);
            return $"Added table {number} ({rows.Length}×{rows.Max(r => r.Length)}) at p{result.First}–p{result.Last}.";
        }, cancellationToken, undo: "add table", timeout: TimeSpan.FromSeconds(120));

    internal static int TableNumberAt(Word.Document d, int position)
    {
        var tables = d.Tables;
        for (var i = 1; i <= tables.Count; i++)
        {
            var range = tables[i].Range;
            if (position >= range.Start && position <= range.End)
            {
                return i;
            }
        }

        return tables.Count;
    }

    [McpServerTool(Name = "update_table")]
    [Description("Change a table. Order of operations: delete/add rows and columns → set cell text → format the selected `cells` → merge → split → sort. " +
        "cells selects what the formatting options apply to: all | header | body | row:2 | rows:2-4 | col:3 | cols:2-3 | 2,1:3,4 (row,col:row,col). " +
        "delete=true removes the table.")]
    public Task<string> UpdateTable(
        [Description("Table number (table:N).")] int table,
        [Description("Delete the whole table.")] bool delete = false,
        [Description("Insert rows: count and where, e.g. \"2 after 3\" (2 rows after row 3), \"1 before 1\", \"1\" (one at the end).")] string? addRows = null,
        [Description("Delete rows, e.g. \"4\" or \"2-3\".")] string? deleteRows = null,
        [Description("Insert columns, e.g. \"1 after 2\", \"1\" (at the right end).")] string? addColumns = null,
        [Description("Delete columns, e.g. \"3\" or \"2-3\".")] string? deleteColumns = null,
        [Description("Set cell contents.")] CellText[]? setCells = null,
        [Description("Which cells the formatting options below apply to (default all).")] string cells = "all",
        [Description("Cell background color; 'none' clears.")] string? shading = null,
        [Description("Horizontal text alignment in the cells: left | center | right | justify.")] string? textAlign = null,
        [Description("Vertical alignment: top | center | bottom.")] string? verticalAlign = null,
        [Description("Bold text.")] bool? bold = null,
        [Description("Italic text.")] bool? italic = null,
        [Description("Text color.")] string? color = null,
        [Description("Font size (points).")] double? fontSize = null,
        [Description("Font name.")] string? font = null,
        [Description("Borders of the whole table (cells=all) or of the selected block of cells (outer sides = the block's outline). " + BorderSpec.Help)] string? borders = null,
        [Description("Default color for border items without one.")] string? borderColor = null,
        [Description("Default width (points) for border items without one; 0.5 if not given.")] double? borderWidth = null,
        [Description("Diagonal header (斜线表头) in cell 1,1 (or the first selected cell when cells is given): \"星期/节次\" = top-right label / bottom-left label. " +
            "Draws the diagonal line and lays out both labels; merge first if the corner spans several cells.")] string? diagonalHeader = null,
        [Description("Merge a block of cells: \"r1,c1:r2,c2\".")] string? merge = null,
        [Description("Split a cell: \"r,c into RxC\" e.g. \"2,1 into 2x1\".")] string? split = null,
        [Description("Table style name.")] string? style = null,
        [Description("Number of header rows that repeat at the top of each page (0 turns off).")] int? headerRows = null,
        [Description("Table style option: banded rows.")] bool? bandedRows = null,
        [Description("Table style option: emphasize first column.")] bool? firstColumn = null,
        [Description("Table width: \"100%\", \"80%\" or points.")] string? width = null,
        [Description("Column widths, points or percentages, one per column.")] string[]? columnWidths = null,
        [Description("contents | window | fixed")] string? autofit = null,
        [Description("Table alignment on the page: left | center | right.")] string? align = null,
        [Description("Minimum row height for the selected rows (points).")] double? rowHeight = null,
        [Description("Sort the body rows by this column (1-based); prefix with - for descending, e.g. \"-3\".")] string? sortBy = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var t = Wd.Table(d, table);
            var done = new List<string>();
            if (delete)
            {
                t.Delete();
                return $"Deleted table {table}.";
            }

            if (deleteRows != null)
            {
                var (from, to) = Span(deleteRows);
                for (var r = to; r >= from; r--)
                {
                    t.Rows[r].Delete();
                }

                done.Add($"deleted rows {deleteRows}");
            }

            if (deleteColumns != null)
            {
                var (from, to) = Span(deleteColumns);
                for (var c = to; c >= from; c--)
                {
                    DeleteColumn(t, c);
                }

                done.Add($"deleted columns {deleteColumns}");
            }

            if (addRows != null)
            {
                var (count, before, anchor) = Insertion(addRows, t.Rows.Count);
                var firstNew = before ? anchor : Math.Min(anchor, t.Rows.Count) + 1;
                for (var i = 0; i < count; i++)
                {
                    if (before)
                    {
                        t.Rows.Add(t.Rows[anchor]);
                    }
                    else if (anchor >= t.Rows.Count)
                    {
                        t.Rows.Add();
                    }
                    else
                    {
                        t.Rows.Add(t.Rows[anchor + 1]);
                    }
                }

                FullGrid(t, firstNew, count);
                done.Add($"added {count} row(s)");
            }

            if (addColumns != null)
            {
                var (count, before, anchor) = Insertion(addColumns, t.Columns.Count);
                for (var i = 0; i < count; i++)
                {
                    if (before)
                    {
                        t.Columns.Add(t.Columns[anchor]);
                    }
                    else if (anchor >= t.Columns.Count)
                    {
                        t.Columns.Add();
                    }
                    else
                    {
                        t.Columns.Add(t.Columns[anchor + 1]);
                    }
                }

                done.Add($"added {count} column(s)");
            }

            if (setCells != null)
            {
                var inserter = new ContentInserter(d);
                foreach (var cell in setCells)
                {
                    var target = Wd.Try(() => t.Cell(cell.Row, cell.Column)) ?? throw new McpException(MissingCell(t, cell.Row, cell.Column));
                    SetCellText(d, inserter, target, cell.Text);
                }

                done.Add($"set {setCells.Length} cell(s)");
            }

            var selected = Select(t, cells);
            var formatted = false;
            foreach (var cell in selected)
            {
                if (shading != null)
                {
                    cell.Shading.BackgroundPatternColor = (Word.WdColor)Units.Bgr(shading);
                    formatted = true;
                }

                if (textAlign != null)
                {
                    cell.Range.ParagraphFormat.Alignment = Units.Alignment(textAlign);
                    formatted = true;
                }

                if (verticalAlign != null)
                {
                    cell.VerticalAlignment = verticalAlign.ToLowerInvariant() switch
                    {
                        "center" or "middle" => Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter,
                        "bottom" => Word.WdCellVerticalAlignment.wdCellAlignVerticalBottom,
                        _ => Word.WdCellVerticalAlignment.wdCellAlignVerticalTop,
                    };
                    formatted = true;
                }

                var f = cell.Range.Font;
                if (bold is { } b)
                {
                    f.Bold = b ? 1 : 0;
                    formatted = true;
                }

                if (italic is { } i)
                {
                    f.Italic = i ? 1 : 0;
                    formatted = true;
                }

                if (color != null)
                {
                    Units.SetFontColor(f, color);
                    formatted = true;
                }

                if (fontSize is { } size)
                {
                    f.Size = (float)size;
                    formatted = true;
                }

                if (font != null)
                {
                    f.Name = font;
                    f.NameFarEast = font;
                    formatted = true;
                }

                if (rowHeight is { } height)
                {
                    cell.HeightRule = Word.WdRowHeightRule.wdRowHeightAtLeast;
                    cell.Height = (float)height;
                    formatted = true;
                }
            }

            if (borders != null)
            {
                CellBorders(t, selected, cells, borders, borderColor, borderWidth);
                formatted = true;
            }

            if (formatted)
            {
                done.Add($"formatted {selected.Count} cell(s) ({cells})");
            }

            if (style != null)
            {
                var tableStyle = new StyleResolver(d).Lookup(style, "table") ?? throw new McpException($"Table style '{style}' does not exist.");
                t.set_Style(tableStyle);
                done.Add($"style {style}");
            }

            if (headerRows is { } headers)
            {
                for (var r = 1; r <= t.Rows.Count; r++)
                {
                    t.Rows[r].HeadingFormat = r <= headers ? -1 : 0;
                }

                t.ApplyStyleHeadingRows = headers > 0;
                done.Add($"{headers} header row(s)");
            }

            if (bandedRows is { } banded)
            {
                t.ApplyStyleRowBands = banded;
                done.Add($"banded rows {(banded ? "on" : "off")}");
            }

            if (firstColumn is { } firstCol)
            {
                t.ApplyStyleFirstColumn = firstCol;
                done.Add($"first column {(firstCol ? "on" : "off")}");
            }

            if (autofit != null)
            {
                t.AutoFitBehavior(autofit.ToLowerInvariant() switch
                {
                    "contents" or "content" => Word.WdAutoFitBehavior.wdAutoFitContent,
                    "window" => Word.WdAutoFitBehavior.wdAutoFitWindow,
                    _ => Word.WdAutoFitBehavior.wdAutoFitFixed,
                });
                done.Add($"autofit {autofit}");
            }

            if (width != null)
            {
                if (width.EndsWith('%'))
                {
                    t.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
                    t.PreferredWidth = float.Parse(width[..^1], CultureInfo.InvariantCulture);
                }
                else
                {
                    t.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                    t.PreferredWidth = (float)MdAttrs.Points(width);
                }

                done.Add($"width {width}");
            }

            if (columnWidths != null)
            {
                done.Add("column widths" + SetColumnWidths(d, t, columnWidths));
            }

            if (align != null)
            {
                t.Rows.Alignment = align.ToLowerInvariant() switch
                {
                    "center" => Word.WdRowAlignment.wdAlignRowCenter,
                    "right" => Word.WdRowAlignment.wdAlignRowRight,
                    _ => Word.WdRowAlignment.wdAlignRowLeft,
                };
                done.Add($"aligned {align}");
            }

            // 斜线表头的格子按合并前选中的位置记下，合并后原来的单元格对象可能已经没了
            var corner = cells.Trim().Equals("all", StringComparison.OrdinalIgnoreCase) || selected.Count == 0
                ? (Row: 1, Column: 1)
                : (Row: selected[0].RowIndex, Column: selected[0].ColumnIndex);
            if (merge != null)
            {
                var (r1, c1, r2, c2) = Block(merge);
                var first = t.Cell(r1, c1);
                first.Merge(t.Cell(r2, c2));
                done.Add($"merged {merge}");
            }

            if (split != null)
            {
                var parts = split.Split("into", StringSplitOptions.TrimEntries);
                var position = parts[0].Split(',', StringSplitOptions.TrimEntries);
                var shape = parts.Length > 1 ? parts[1].ToLowerInvariant().Split('x', StringSplitOptions.TrimEntries) : ["1", "2"];
                t.Cell(int.Parse(position[0]), int.Parse(position[1])).Split(int.Parse(shape[0]), int.Parse(shape[1]));
                done.Add($"split {split}");
            }

            if (diagonalHeader != null)
            {
                DiagonalHeader(t, corner.Row, corner.Column, diagonalHeader, borderWidth, borderColor);
                done.Add($"diagonal header in cell ({corner.Row},{corner.Column})");
            }

            if (sortBy != null)
            {
                var descending = sortBy.StartsWith('-');
                var column = int.Parse(sortBy.TrimStart('-', '+'), CultureInfo.InvariantCulture);
                var hasHeader = t.Rows[1].HeadingFormat == -1 || t.ApplyStyleHeadingRows;
                t.Sort(ExcludeHeader: hasHeader, FieldNumber: column, SortFieldType: Word.WdSortFieldType.wdSortFieldAlphanumeric,
                    SortOrder: descending ? Word.WdSortOrder.wdSortOrderDescending : Word.WdSortOrder.wdSortOrderAscending);
                done.Add($"sorted by column {column}{(descending ? " descending" : "")}");
            }

            Wd.Reveal(t.Range);
            return done.Count == 0 ? "Nothing to change." : $"Table {table}: {string.Join(", ", done)}. Now {t.Rows.Count} rows × {t.Columns.Count} columns.{Fonts.Note(font)}";
        }, cancellationToken, undo: "update table", timeout: TimeSpan.FromSeconds(120));

    private static void SetCellText(Word.Document d, ContentInserter inserter, Word.Cell cell, string text)
    {
        var range = cell.Range;
        range.SetRange(range.Start, range.End - 1);
        var plain = text.IndexOfAny(['*', '[', '$', '<', '`', '~', '\n', '^', '{', '\\']) < 0;
        if (plain)
        {
            range.Text = text;
            return;
        }

        if (range.Start == range.End)
        {
            inserter.Insert(text, new Target(range, false, "cell"), "replace");
        }
        else
        {
            range.Delete();
            var empty = cell.Range;
            empty.SetRange(empty.Start, empty.Start);
            inserter.Insert(text, new Target(empty, false, "cell"), "replace");
        }
    }

    private static (int From, int To) Span(string spec)
    {
        var bits = spec.Split('-', StringSplitOptions.TrimEntries);
        var from = int.Parse(bits[0], CultureInfo.InvariantCulture);
        var to = bits.Length > 1 ? int.Parse(bits[1], CultureInfo.InvariantCulture) : from;
        return (Math.Min(from, to), Math.Max(from, to));
    }

    /// <summary>"2 after 3" → (2, false, 3)；"1 before 1"；"3" → 3 个加在末尾。</summary>
    private static (int Count, bool Before, int Anchor) Insertion(string spec, int total)
    {
        var words = spec.ToLowerInvariant().Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var count = int.Parse(words[0], CultureInfo.InvariantCulture);
        if (words.Length >= 3)
        {
            return (count, words[1] == "before", int.Parse(words[2], CultureInfo.InvariantCulture));
        }

        return (count, false, total);
    }

    private static (int R1, int C1, int R2, int C2) Block(string spec)
    {
        var corners = spec.Split(':', StringSplitOptions.TrimEntries);
        var a = corners[0].Split(',', StringSplitOptions.TrimEntries).Select(int.Parse).ToArray();
        var b = corners.Length > 1 ? corners[1].Split(',', StringSplitOptions.TrimEntries).Select(int.Parse).ToArray() : a;
        return (Math.Min(a[0], b[0]), Math.Min(a[1], b[1]), Math.Max(a[0], b[0]), Math.Max(a[1], b[1]));
    }

    /// <summary>按选择写法挑出单元格。逐格遍历（合并过的表格不能按列取单元格）。</summary>
    private static List<Word.Cell> Select(Word.Table t, string spec)
    {
        var s = spec.Trim().ToLowerInvariant();
        var rows = t.Rows.Count;
        var headerCount = 0;
        for (var r = 1; r <= rows && Wd.Try(() => t.Rows[r].HeadingFormat) == -1; r++)
        {
            headerCount = r;
        }

        // 列号按网格算（见 GridCells），横向合并的格子归它的第一列
        Func<int, int, int, bool> include = s switch
        {
            "all" => (_, _, _) => true,
            "header" => (r, _, _) => r <= Math.Max(headerCount, 1),
            "body" => (r, _, _) => r > Math.Max(headerCount, 1),
            _ when s.StartsWith("row:", StringComparison.Ordinal) || s.StartsWith("rows:", StringComparison.Ordinal) =>
                Span(s[(s.IndexOf(':') + 1)..]) is var (from, to) ? (r, _, _) => r >= from && r <= to : (_, _, _) => false,
            _ when s.StartsWith("col:", StringComparison.Ordinal) || s.StartsWith("cols:", StringComparison.Ordinal) =>
                Span(s[(s.IndexOf(':') + 1)..]) is var (from, to) ? (_, c, _) => c >= from && c <= to : (_, _, _) => false,
            _ when s.Contains(',') => Block(s) is var (r1, c1, r2, c2) ? (r, c, _) => r >= r1 && r <= r2 && c >= c1 && c <= c2 : (_, _, _) => false,
            _ => throw new McpException($"Invalid cells '{spec}'. Use all, header, body, row:2, rows:2-4, col:3, cols:2-3 or r1,c1:r2,c2."),
        };

        var grid = s.StartsWith("col", StringComparison.Ordinal) || s.Contains(',') ? GridCells(t) : null;
        var result = new List<Word.Cell>();
        var (previousRow, index) = (-1, 0);
        foreach (Word.Cell cell in t.Range.Cells)
        {
            var row = cell.RowIndex;
            (previousRow, index) = row == previousRow ? (previousRow, index + 1) : (row, 0);
            var (first, span) = grid != null && row - 1 < grid.Count && index < grid[row - 1].Count
                ? grid[row - 1][index]
                : (cell.ColumnIndex - 1, 1);
            if (include(row, first + 1, first + span))
            {
                result.Add(cell);
            }
        }

        return result;
    }

    /// <summary>斜线表头：左上到右下的斜线，右上一行靠右写列的类别，左下一行靠左写行的类别。</summary>
    private static void DiagonalHeader(Word.Table t, int row, int column, string spec, double? width, string? color)
    {
        var labels = spec.Split(['/', '|', '\\'], 2, StringSplitOptions.TrimEntries);
        if (labels.Length != 2)
        {
            throw new McpException("diagonalHeader takes two labels, top-right/bottom-left, e.g. \"星期/节次\".");
        }

        var cell = Wd.Try(() => t.Cell(row, column)) ?? throw new McpException($"Cell ({row},{column}) does not exist.");
        cell.Range.Text = labels[0] + "\r" + labels[1];
        var paragraphs = cell.Range.Paragraphs;
        for (var i = 1; i <= paragraphs.Count; i++)
        {
            var pf = paragraphs[i].Range.ParagraphFormat;
            pf.CharacterUnitFirstLineIndent = 0;
            pf.CharacterUnitLeftIndent = 0;
            pf.FirstLineIndent = 0;
            pf.LeftIndent = 0;
            pf.RightIndent = 0;
            pf.Alignment = i == 1 ? Word.WdParagraphAlignment.wdAlignParagraphRight : Word.WdParagraphAlignment.wdAlignParagraphLeft;
        }

        cell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
        BorderSpec.Apply(cell.Borders[Word.WdBorderType.wdBorderDiagonalDown], new BorderLine(width ?? 0.5, color, "single"));
    }

    /// <summary>
    /// 按 <see cref="BorderSpec"/> 设边框，只改点名的边。整张表用表格的边框集合；选中一块单元格时，
    /// top/bottom/left/right 是这块的外框，insideH/insideV 是块内的线，header 是表头最后一行的下边。
    /// </summary>
    internal static void CellBorders(Word.Table t, List<Word.Cell> selected, string cells, string spec, string? color, double? width)
    {
        var sides = BorderSpec.Parse(spec, color, width).Sides;
        var headerRows = 0;
        for (var r = 1; r <= t.Rows.Count && Wd.Try(() => t.Rows[r].HeadingFormat) == -1; r++)
        {
            headerRows = r;
        }

        if (cells.Trim().Equals("all", StringComparison.OrdinalIgnoreCase))
        {
            var b = t.Borders;
            foreach (var (side, type) in new[]
                     {
                         ("top", Word.WdBorderType.wdBorderTop), ("bottom", Word.WdBorderType.wdBorderBottom),
                         ("left", Word.WdBorderType.wdBorderLeft), ("right", Word.WdBorderType.wdBorderRight),
                         ("insideH", Word.WdBorderType.wdBorderHorizontal), ("insideV", Word.WdBorderType.wdBorderVertical),
                         ("diagonalDown", Word.WdBorderType.wdBorderDiagonalDown), ("diagonalUp", Word.WdBorderType.wdBorderDiagonalUp),
                     })
            {
                if (sides.TryGetValue(side, out var line))
                {
                    BorderSpec.Apply(b[type], line);
                }
            }

            if (sides.TryGetValue("header", out var header))
            {
                foreach (Word.Cell cell in t.Range.Cells)
                {
                    if (cell.RowIndex == Math.Max(headerRows, 1))
                    {
                        BorderSpec.Apply(cell.Borders[Word.WdBorderType.wdBorderBottom], header);
                    }
                }
            }

            return;
        }

        if (selected.Count == 0)
        {
            return;
        }

        // 合并过的表格每行列数不同：左右边按每行里选中的最左、最右一格算
        var top = selected.Min(c => c.RowIndex);
        var bottom = selected.Max(c => c.RowIndex);
        var leftmost = selected.GroupBy(c => c.RowIndex).ToDictionary(g => g.Key, g => g.Min(c => c.ColumnIndex));
        var rightmost = selected.GroupBy(c => c.RowIndex).ToDictionary(g => g.Key, g => g.Max(c => c.ColumnIndex));
        foreach (var cell in selected)
        {
            var b = cell.Borders;
            var (row, column) = (cell.RowIndex, cell.ColumnIndex);
            void Set(string side, Word.WdBorderType type, bool applies)
            {
                if (applies && sides.TryGetValue(side, out var line))
                {
                    BorderSpec.Apply(b[type], line);
                }
            }

            Set("top", Word.WdBorderType.wdBorderTop, row == top);
            Set("bottom", Word.WdBorderType.wdBorderBottom, row == bottom);
            Set("left", Word.WdBorderType.wdBorderLeft, column == leftmost[row]);
            Set("right", Word.WdBorderType.wdBorderRight, column == rightmost[row]);
            Set("insideH", Word.WdBorderType.wdBorderTop, row > top);
            Set("insideH", Word.WdBorderType.wdBorderBottom, row < bottom);
            Set("insideV", Word.WdBorderType.wdBorderLeft, column > leftmost[row]);
            Set("insideV", Word.WdBorderType.wdBorderRight, column < rightmost[row]);
            Set("header", Word.WdBorderType.wdBorderBottom, row == Math.Max(headerRows, 1));
            Set("diagonalDown", Word.WdBorderType.wdBorderDiagonalDown, true);
            Set("diagonalUp", Word.WdBorderType.wdBorderDiagonalUp, true);
        }
    }

    /// <summary>设列宽，返回给模型的提示（总宽超出版心时）。</summary>
    private static string SetColumnWidths(Word.Document d, Word.Table t, string[] widths)
    {
        var setup = t.Range.Sections[1].PageSetup;
        var textWidth = setup.PageWidth - setup.LeftMargin - setup.RightMargin - setup.Gutter;
        var points = widths.Select(w => w.EndsWith('%')
            ? textWidth * double.Parse(w[..^1], CultureInfo.InvariantCulture) / 100
            : MdAttrs.Points(w)).ToList();
        t.AllowAutoFit = false;

        // 有合并的表格里 ColumnIndex 只是格子在本行的序号，竖向合并的下半截 COM 根本不列出来：
        // 按表格 XML（gridSpan / vMerge）算出每个格子横跨的网格列，宽度取这几列之和
        var grid = GridCells(t);
        var columns = grid?.Max(r => r.Count == 0 ? 0 : r[^1].Start + r[^1].Span) ?? 0;
        if (grid != null && columns != points.Count)
        {
            throw new McpException($"The table has {columns} columns but {points.Count} widths were given.");
        }

        var row = 0;
        var index = 0;
        var previousRow = -1;
        foreach (Word.Cell cell in t.Range.Cells)
        {
            if (cell.RowIndex != previousRow)
            {
                (previousRow, row, index) = (cell.RowIndex, cell.RowIndex - 1, 0);
            }

            var (first, span) = grid != null && row < grid.Count && index < grid[row].Count ? grid[row][index] : (cell.ColumnIndex - 1, 1);
            index++;
            if (first + span <= points.Count)
            {
                cell.SetWidth((float)points.Skip(first).Take(span).Sum(), Word.WdRulerStyle.wdAdjustNone);
            }
        }

        var total = points.Sum();
        return total > textWidth + 1
            ? $" (they add up to {Wd.Round(total)}pt, wider than the {Wd.Round(textWidth)}pt text area, so the table sticks out into the margin)"
            : "";
    }

    /// <summary>新加的行照抄了相邻行的合并（比如"合计"行前两格合并），拆回完整的列，免得新行少格子。</summary>
    private static void FullGrid(Word.Table t, int firstRow, int count)
    {
        if (GridCells(t) is not { } grid)
        {
            return;
        }

        for (var r = firstRow; r < firstRow + count && r - 1 < grid.Count; r++)
        {
            var row = r;
            var cells = grid[r - 1];
            for (var i = cells.Count - 1; i >= 0; i--)
            {
                var (index, span) = (i + 1, cells[i].Span);
                if (span > 1)
                {
                    Wd.Try(() =>
                    {
                        t.Cell(row, index).Split(1, span);
                        return true;
                    });
                }
            }
        }
    }

    private static string MissingCell(Word.Table t, int row, int column)
    {
        var cells = GridCells(t) is { } grid && row >= 1 && row <= grid.Count ? grid[row - 1].Count : -1;
        return cells < 0
            ? $"Cell ({row},{column}) does not exist: the table has {t.Rows.Count} rows."
            : $"Cell ({row},{column}) does not exist: row {row} has {cells} cells because some are merged (read_document shows them as < and ^). " +
              "Address a merged cell by its first cell, or split it with update_table split.";
    }

    /// <summary>
    /// 表格每一行里 COM 能列出的格子（竖向合并的延续格不算）各自的起始网格列和横跨列数，从表格的 XML 读；读不到返回 null。
    /// </summary>
    private static List<List<(int Start, int Span)>>? GridCells(Word.Table t)
    {
        var body = Wd.Try(() => FlatOpc.Parse(t.Range.WordOpenXML))?.Xml(FlatOpc.DocumentPart)?.Root?.Element(Ns.W + "body");
        if (body?.Element(Ns.W + "tbl") is not { } tbl)
        {
            return null;
        }

        var rows = new List<List<(int Start, int Span)>>();
        foreach (var tr in tbl.Elements(Ns.W + "tr"))
        {
            var cells = new List<(int Start, int Span)>();
            var column = int.TryParse(tr.Element(Ns.W + "trPr")?.Element(Ns.W + "gridBefore").Val(), out var before) ? before : 0;
            foreach (var tc in tr.Elements(Ns.W + "tc"))
            {
                var tcPr = tc.Element(Ns.W + "tcPr");
                var span = int.TryParse(tcPr?.Element(Ns.W + "gridSpan").Val(), out var n) && n > 0 ? n : 1;
                var merge = tcPr?.Element(Ns.W + "vMerge");
                if (merge == null || merge.Val() == "restart")
                {
                    cells.Add((column, span));
                }

                column += span;
            }

            rows.Add(cells);
        }

        return rows;
    }

    private static void DeleteColumn(Word.Table t, int column)
    {
        // 有横向合并的表格不能用 Columns(n)：逐格删除该列的单元格
        if (Wd.Try(() => t.Columns[column]) is { } col && Wd.Try(() =>
            {
                col.Delete();
                return true;
            }))
        {
            return;
        }

        var cells = new List<Word.Cell>();
        foreach (Word.Cell cell in t.Range.Cells)
        {
            if (cell.ColumnIndex == column)
            {
                cells.Add(cell);
            }
        }

        foreach (var cell in cells.AsEnumerable().Reverse())
        {
            cell.Delete(Word.WdDeleteCells.wdDeleteCellsShiftLeft);
        }
    }
}
