using System.Xml.Linq;

namespace WordMcp.OpenXml;

/// <summary>WordprocessingML 及相关部件用到的 XML 命名空间。</summary>
internal static class Ns
{
    public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    public static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    public static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public static readonly XNamespace Cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    public static readonly XNamespace Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    public static readonly XNamespace Wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    public static readonly XNamespace Wpg = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    public static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    public static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    public static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    public static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

    public const string OfficeDocumentRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    public const string StylesRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
    public const string NumberingRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
    public const string HyperlinkRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
    public const string ImageRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
    public const string ChartRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
    public const string ChartExRel = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
    public const string ChartStyleRel = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
    public const string ChartColorsRel = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
    public const string FootnotesRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
    public const string EndnotesRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";
    public const string CommentsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
    public const string ThemeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

    /// <summary>w:val 等 WordprocessingML 属性。</summary>
    public static string? Val(this XElement? element, string name = "val") => element?.Attribute(W + name)?.Value;

    /// <summary>开关属性（w:b、w:i……）：存在且 val 不是 0/false/off 即为真；不存在为 null。</summary>
    public static bool? Toggle(this XElement? element)
    {
        if (element == null)
        {
            return null;
        }

        var val = element.Val();
        return val is null or "1" or "true" or "on";
    }
}
