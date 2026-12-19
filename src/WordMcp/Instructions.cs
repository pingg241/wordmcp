namespace WordMcp;

/// <summary>
/// 发给 MCP 客户端的服务说明：模型据此理解单位、定位写法和 markdown 写法。
/// 有的客户端（如 pi）不把服务说明交给模型，所以 markdown 写法也放进 insert_content 的说明里，全文还能用 get_guide 工具取。
/// </summary>
internal static class Instructions
{
    /// <summary>markdown 写法（insert_content 的说明里也用）。</summary>
    public const string Notation =
        """
        Markdown notation, one paragraph per line (one blank line between paragraphs is ignored; every further blank line in a row adds an empty paragraph, though before/after spacing is the cleaner way to add space):
          # … ######### headings (Heading 1–9 styles), - / 1. lists (indent two spaces per level), > quote, ``` code ```, | tables | (cell `<` merges into the cell
          on its left, `^` into the cell above; a {style="Grid Table 4 Accent 1" widths=30%,70% header=1 borders=threeLine autofit} line after the table),
          $inline LaTeX$ and $$display LaTeX$$ equations ($$…$$ (1) numbers it, number at the right margin), ![alt](C:/path/pic.png){width=200} images, [text](https://…) and [text](#bookmark) links,
          **bold** *italic* ~~strike~~ `code` <u>u</u> <sup>sup</sup> <sub>sub</sub> ^[footnote text], <br> line break inside a paragraph (Shift+Enter; in a
          table cell it starts a new paragraph); runs of 3+ underscores (____) stay literal fill-in blanks,
          [text]{color=#C00000 size=14 font="黑体" highlight=yellow bg=#EEEEEE u caps style="Strong"} spans,
          trailing paragraph attributes {style="Title" align=center firstline=2ch before=6 after=6 line=1.5 keep pagebreak size=12 font="宋体"
          borders=bottom:1.5 bg=#F2F2F2 tabs=center:middle,right:end:dots} (firstline=0 cancels an inherited "2ch"); a line holding only {…}
          is an empty paragraph with those attributes, e.g. {line=60pt} for a fixed-height gap,
          {#name} bookmarks, [[pagebreak]] [[columnbreak]] [[section nextPage|continuous]] [[toc 1-3]] [[caption 图]] text, [[field CODE]] [[page]] [[pages]] [[ref name]].
          read_document returns the same notation, plus [[image 1: …]], [[chart 1: …]], [[comment 1: …]] and {++inserted++} {--deleted--} markers.
        """;

    public const string Text =
        """
        Controls the Microsoft Word application running on this Windows machine; the user sees every change live, and each tool call is one undo step in Word (undo reverts it).
        - Units are points (1/72 inch; 1 cm = 28.35 pt); most length parameters also take "2cm", "10mm", "0.5in". Paragraphs are numbered from 1 exactly like
          Word's Paragraphs collection (a table cell's paragraphs count, and so does each table row's end mark). Tables, images, charts, equations, comments,
          footnotes are numbered from 1 in document order, the same numbers read_document and get_outline show.
        - Tools act on the current document: the one most recently opened, created or targeted via the `document` parameter.
        - Workflow: get_outline → read_document (paragraphs tagged [p12]) → edit → render_pages to look at the result → fix what is wrong.
        - Locations (`at` / `location` parameters): start | end | all | selection | p:12 | p:12-15 | p:3,7,9-11 | heading:<text> | under:<heading text>
          (the heading and everything below it) | table:2 | table:2/cell:3,1 | bookmark:<name> | text:"<exact text>" (#2 = 2nd match, #all) |
          chars:100-200 | image:1 | chart:1 | equation:1 | comment:1 | footnote:1 | header:1 | footer:1/first. Narrow with '/': p:5/text:"foo", table:1/cell:1,1/p:2.
        - Content is written and read as markdown.

        """ + Notation + "\n" +
        """
        - Style names: use the English names read_document/list_styles show (Heading 1, Title, Caption, Table Grid …); localized names work too.
          Prefer styles (set_style creates or changes one) over direct formatting for consistent documents; set_heading_numbering for 1 / 1.1 / 一、 numbering.
        - Tables: add_table / update_table (cells, rows, columns, merge, shading, borders, widths, diagonal header, sort). Borders take per-side items such as
          "threeLine" (三线表), "none", or "all:0.5,top:1.5,bottom:1.5,left:none,right:none". Charts: add_chart / get_chart / update_chart
          (native Word charts, no Excel needed; data edits keep the formatting). Pictures, shapes, text boxes: update_object (size, wrap, position), add_shape.
        - Lists: set_list (1. / 一、 / 第一条 …; several places at once form one list). Page layout: page_setup, set_header_footer (page numbers via
          [[page]] / [[pages]]), set_watermark. References: add_caption, insert_cross_reference, manage_bookmarks, update_fields (refreshes TOC,
          caption numbers and cross-references; run it after big edits).
          Review: add_comment / list_comments / update_comment, track_changes / list_revisions / review_revisions.
        - When the user refers to "this" or "the selected …", call get_selection.
        - Anything without a dedicated tool is reachable through com_invoke, which exposes the full Word object model (the VBA API).
          Use action=members to explore an object.
        """;
}
