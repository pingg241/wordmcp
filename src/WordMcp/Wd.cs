using System.Runtime.InteropServices;
using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>Word COM 对象的通用辅助方法。都必须在 STA 线程上调用。</summary>
internal static class Wd
{
    private const int MaxTextLength = 1000;

    /// <summary>
    /// 读取对当前对象不适用的属性：COM 报错、E_NOTIMPL，或 E_INVALIDARG（互操作层把它变成 ArgumentException）时返回默认值。
    /// </summary>
    public static T? Try<T>(Func<T> read)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is COMException or NotImplementedException or InvalidCastException or ArgumentException or InvalidComObjectException)
        {
            return default;
        }
    }

    /// <summary>文档名。未保存的文档有时 Name 读出空串，这时退而用窗口标题。</summary>
    public static string Name(Word.Document document)
    {
        if (Try(() => document.Name) is { Length: > 0 } name)
        {
            return name;
        }

        var caption = Try(() => document.Windows[1].Caption) ?? "";
        var colon = caption.LastIndexOf(':');
        return colon > 0 && int.TryParse(caption[(colon + 1)..], out _) ? caption[..colon] : caption;
    }

    public static string? Truncate(string? text, int max = MaxTextLength) =>
        text == null || text.Length <= max ? text : text[..max] + "…";

    public static double Round(double value) => Math.Round(value, 1);

    public static string FullPath(string path, string what = "File")
    {
        var full = Path.GetFullPath(path);
        return File.Exists(full) ? full : throw new McpException($"{what} not found: {full}");
    }

    /// <summary>整篇正文的 OOXML 读成模型。一次 COM 调用，几十毫秒。</summary>
    public static DocModel Read(Word.Document document) => DocReader.Read(FlatOpc.Parse(document.Content.WordOpenXML));

    public static DocModel Read(Word.Document document, out StyleSheet styles) =>
        DocReader.Read(FlatOpc.Parse(document.Content.WordOpenXML), out styles);

    public static Word.Paragraph Paragraph(Word.Document document, int index)
    {
        var count = document.Paragraphs.Count;
        if (index < 1 || index > count)
        {
            throw new McpException($"Paragraph {index} does not exist; the document has {count} paragraphs.");
        }

        return document.Paragraphs[index];
    }

    public static Word.Table Table(Word.Document document, int index)
    {
        var count = document.Tables.Count;
        if (index < 1 || index > count)
        {
            throw new McpException(count == 0 ? "The document has no tables." : $"Table {index} does not exist; the document has {count} tables.");
        }

        return document.Tables[index];
    }

    /// <summary>位置所在段落的编号。Range(0, x).Paragraphs 数的是与 [0, x) 重叠的段落，x 恰在段首时不含 x 所在的段。</summary>
    public static int ParagraphIndexAt(Word.Document document, int position)
    {
        if (position <= 0)
        {
            return 1;
        }

        var before = document.Range(0, position).Paragraphs.Count;
        var start = document.Range(position, position).Paragraphs[1].Range.Start;
        return start == position ? before + 1 : before;
    }

    /// <summary>范围覆盖的段落编号区间。</summary>
    public static (int First, int Last) ParagraphSpan(Word.Document document, Word.Range range)
    {
        var first = ParagraphIndexAt(document, range.Start);
        return (first, first + Math.Max(range.Paragraphs.Count - 1, 0));
    }

    /// <summary>
    /// 样式勾了"不在相同样式的段落间添加空格"（编号后 Word 换上的"列出段落"就是）时，段落自己设的段前段后在同样式段落之间不显示。
    /// COM 没有逐段关掉它的办法，只能提醒；没有自己设间距的段落不提醒。
    /// </summary>
    public static string SwallowedSpacingNote(Word.Range range)
    {
        foreach (Word.Paragraph p in range.Paragraphs)
        {
            var name = Try(() => p.get_Style() is Word.Style { NoSpaceBetweenParagraphsOfSameStyle: true } style &&
                (Math.Abs(p.SpaceAfter - style.ParagraphFormat.SpaceAfter) > 0.1 || Math.Abs(p.SpaceBefore - style.ParagraphFormat.SpaceBefore) > 0.1)
                    ? style.NameLocal
                    : null);
            if (name != null)
            {
                return $" Note: style '{name}' adds no space between paragraphs of the same style, so the before/after spacing set here does not show " +
                       "between them. For a gap (e.g. answer space under a question), insert an empty paragraph instead: a markdown line holding only {line=40pt}.";
            }
        }

        return "";
    }

    /// <summary>显示用的文本：段落标记、单元格标记、手动换行等 Word 控制字符换成可读的形式。</summary>
    public static string CleanText(string? text) => (text ?? "")
        .Replace("\r\a", "\n").Replace('\a', ' ').Replace('\r', '\n').Replace('\v', '\n').Replace('\f', '\n')
        .Replace("\u0001", "").Replace("\u0002", "").Replace("\u0005", "").Replace('\u001e', '‑').Replace("\u001f", "")
        .TrimEnd('\n');

    /// <summary>让 Word 窗口滚到这个位置，方便用户实时看到修改。失败不影响操作本身。</summary>
    public static void Reveal(Word.Range range)
    {
        try
        {
            var window = range.Document.ActiveWindow;
            window.ScrollIntoView(range, true);
        }
        catch (Exception ex) when (ex is COMException or ArgumentException)
        {
        }
    }

    public static string Points(double value) => $"{Round(value)}pt";
}
