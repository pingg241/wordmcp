namespace WordMcp.Tools;

/// <summary>各工具共用的参数说明。</summary>
internal static class Params
{
    public const string Document = "Document name, path or index; defaults to the current one.";
    public const string Location = "Where: " + Locator.Syntax;
    public const string Markdown = "Content in markdown notation (see insert_content's description or get_guide). One paragraph per line; a single blank line is ignored, each extra blank line in a row adds an empty paragraph.";
    public const string Color = "#RRGGBB, a color name (red, darkblue …) or a theme color (accent1…accent6, text1, text2).";
}
