using System.Runtime.InteropServices;
using System.Xml.Linq;
using WordMcp.OpenXml;

namespace WordMcp;

/// <summary>
/// 按名字找样式并确保它在目标文档里有完整定义。
/// 难点在本地化：中文版 Word 的 Styles["Heading 1"] 直接报错，只认"标题 1"；没用过的内置样式（题注、超链接、网格型……）
/// 只是"潜在样式"，不在 styles.xml 里，插入的 XML 引用它只会得到空定义（实测：表格没边框、链接不变蓝）。
/// 做法：英文名 → 本地名（内置枚举，或在隐藏的临时文档里探测一次），读一下它的 Font 让 Word 按内置定义实例化（实测有效），再取样式表。
/// 名称映射在进程内缓存。只在 STA 线程上使用。
/// </summary>
internal sealed partial class StyleResolver(Word.Document document)
{
    private static readonly Dictionary<string, string> EnglishToLocal = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, string> LocalToEnglish = new(StringComparer.OrdinalIgnoreCase);
    private static bool s_builtinsLoaded;

    // 内置样式的规范英文名（styles.xml 里的 w:name）→ WdBuiltinStyle 成员名
    private static readonly Dictionary<string, string> Builtins = BuildBuiltins();

    private static Dictionary<string, string> BuildBuiltins()
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["Normal"] = "wdStyleNormal", ["Normal Indent"] = "wdStyleNormalIndent", ["footnote text"] = "wdStyleFootnoteText",
            ["annotation text"] = "wdStyleCommentText", ["header"] = "wdStyleHeader", ["footer"] = "wdStyleFooter", ["index heading"] = "wdStyleIndexHeading",
            ["caption"] = "wdStyleCaption", ["table of figures"] = "wdStyleTableOfFigures", ["envelope address"] = "wdStyleEnvelopeAddress",
            ["envelope return"] = "wdStyleEnvelopeReturn", ["footnote reference"] = "wdStyleFootnoteReference", ["annotation reference"] = "wdStyleCommentReference",
            ["line number"] = "wdStyleLineNumber", ["page number"] = "wdStylePageNumber", ["endnote reference"] = "wdStyleEndnoteReference",
            ["endnote text"] = "wdStyleEndnoteText", ["table of authorities"] = "wdStyleTableOfAuthorities", ["macro"] = "wdStyleMacroText",
            ["toa heading"] = "wdStyleTOAHeading", ["List"] = "wdStyleList", ["List Bullet"] = "wdStyleListBullet", ["List Number"] = "wdStyleListNumber",
            ["Title"] = "wdStyleTitle", ["Closing"] = "wdStyleClosing", ["Signature"] = "wdStyleSignature", ["Default Paragraph Font"] = "wdStyleDefaultParagraphFont",
            ["Body Text"] = "wdStyleBodyText", ["Body Text Indent"] = "wdStyleBodyTextIndent", ["List Continue"] = "wdStyleListContinue",
            ["Message Header"] = "wdStyleMessageHeader", ["Subtitle"] = "wdStyleSubtitle", ["Salutation"] = "wdStyleSalutation", ["Date"] = "wdStyleDate",
            ["Body Text First Indent"] = "wdStyleBodyTextFirstIndent", ["Body Text First Indent 2"] = "wdStyleBodyTextFirstIndent2",
            ["Note Heading"] = "wdStyleNoteHeading", ["Body Text 2"] = "wdStyleBodyText2", ["Body Text 3"] = "wdStyleBodyText3",
            ["Body Text Indent 2"] = "wdStyleBodyTextIndent2", ["Body Text Indent 3"] = "wdStyleBodyTextIndent3", ["Block Text"] = "wdStyleBlockQuotation",
            ["Hyperlink"] = "wdStyleHyperlink", ["FollowedHyperlink"] = "wdStyleHyperlinkFollowed", ["Strong"] = "wdStyleStrong", ["Emphasis"] = "wdStyleEmphasis",
            ["Document Map"] = "wdStyleNavPane", ["Plain Text"] = "wdStylePlainText", ["Normal (Web)"] = "wdStyleHtmlNormal", ["HTML Code"] = "wdStyleHtmlCode",
            ["HTML Preformatted"] = "wdStyleHtmlPre", ["Normal Table"] = "wdStyleNormalTable", ["List Paragraph"] = "wdStyleListParagraph", ["Quote"] = "wdStyleQuote",
            ["Intense Quote"] = "wdStyleIntenseQuote", ["Subtle Emphasis"] = "wdStyleSubtleEmphasis", ["Intense Emphasis"] = "wdStyleIntenseEmphasis",
            ["Subtle Reference"] = "wdStyleSubtleReference", ["Intense Reference"] = "wdStyleIntenseReference", ["Book Title"] = "wdStyleBookTitle",
            ["Bibliography"] = "wdStyleBibliography", ["TOC Heading"] = "wdStyleTocHeading",
            ["Light Shading"] = "wdStyleTableLightShading", ["Light List"] = "wdStyleTableLightList", ["Light Grid"] = "wdStyleTableLightGrid",
            ["Medium Shading 1"] = "wdStyleTableMediumShading1", ["Medium Shading 2"] = "wdStyleTableMediumShading2", ["Medium List 1"] = "wdStyleTableMediumList1",
            ["Medium List 2"] = "wdStyleTableMediumList2", ["Medium Grid 1"] = "wdStyleTableMediumGrid1", ["Medium Grid 2"] = "wdStyleTableMediumGrid2",
            ["Medium Grid 3"] = "wdStyleTableMediumGrid3", ["Dark List"] = "wdStyleTableDarkList", ["Colorful Shading"] = "wdStyleTableColorfulShading",
            ["Colorful List"] = "wdStyleTableColorfulList", ["Colorful Grid"] = "wdStyleTableColorfulGrid",
        };
        for (var i = 1; i <= 9; i++)
        {
            map[$"heading {i}"] = $"wdStyleHeading{i}";
            map[$"toc {i}"] = $"wdStyleTOC{i}";
            map[$"index {i}"] = $"wdStyleIndex{i}";
        }

        for (var i = 2; i <= 5; i++)
        {
            map[$"List {i}"] = $"wdStyleList{i}";
            map[$"List Bullet {i}"] = $"wdStyleListBullet{i}";
            map[$"List Number {i}"] = $"wdStyleListNumber{i}";
            map[$"List Continue {i}"] = $"wdStyleListContinue{i}";
        }

        return map;
    }

    /// <summary>目标文档当前的样式表（styles.xml）。</summary>
    public (StyleSheet Sheet, XDocument? Part) Fetch()
    {
        var package = FlatOpc.Parse(document.Range(0, 0).WordOpenXML);
        var part = package.Related(Ns.StylesRel) is { } name ? package.Xml(name) : null;
        return (new StyleSheet(part), part);
    }

    /// <summary>确保这些样式都有定义，返回名字 → id，以及（实例化之后的）样式部件。</summary>
    public (StyleIds Ids, XDocument? Part) Ensure(IEnumerable<(string Name, string Type)> wanted)
    {
        var (sheet, part) = Fetch();
        var ids = new StyleIds();
        var missing = new List<(string Name, string Type)>();
        foreach (var (name, type) in wanted)
        {
            if (Find(sheet, name) is { } id)
            {
                ids.Add(name, type, id);
            }
            else
            {
                missing.Add((name, type));
            }
        }

        if (missing.Count == 0)
        {
            return (ids, part);
        }

        var keys = new List<string>();
        foreach (var (name, type) in missing)
        {
            var style = Lookup(name, type) ?? throw new McpException(
                $"Style '{name}' does not exist in this document. Call list_styles to see the available styles, or set_style to create it.");

            // 读一下字体：潜在的内置样式由此按内置定义实例化，写进 styles.xml
            _ = Wd.Try(() => style.Font.Size);

            // styles.xml 里内置样式用规范英文名，自定义样式就是它自己的名字
            keys.Add(style.BuiltIn ? EnglishName(style.NameLocal) : style.NameLocal);
        }

        (sheet, part) = Fetch();
        for (var i = 0; i < missing.Count; i++)
        {
            var (name, type) = missing[i];
            var id = Find(sheet, keys[i]) ?? Find(sheet, name) ?? throw new McpException(
                $"Style '{name}' could not be prepared for use in this document; try its English name as shown by list_styles.");
            ids.Add(name, type, id);
        }

        return (ids, part);
    }

    /// <summary>样式表里的 id：按规范英文名、自定义样式名，或已知的本地名。</summary>
    private static string? Find(StyleSheet sheet, string name)
    {
        if (sheet.ByName(name) is { } style)
        {
            return style.Id;
        }

        return LocalToEnglish.TryGetValue(name, out var english) && sheet.ByName(english) is { } builtin ? builtin.Id : null;
    }

    /// <summary>COM 里的样式对象：英文内置名先换成本地名。找不到为 null。</summary>
    public Word.Style? Lookup(string name, string type = "paragraph")
    {
        if (Builtins.TryGetValue(name, out var member) && Enum.TryParse<Word.WdBuiltinStyle>(member, out var builtin))
        {
            var style = Wd.Try(() => document.Styles[builtin]);
            if (style != null)
            {
                Remember(name, style.NameLocal);
                return style;
            }
        }

        if (EnglishToLocal.TryGetValue(name, out var local) && Wd.Try(() => document.Styles[local]) is { } cached)
        {
            return cached;
        }

        if (Wd.Try(() => document.Styles[name]) is { } direct)
        {
            return direct;
        }

        // 其余内置样式（Table Grid、Grid Table 4 Accent 1、No Spacing……）：在临时文档里探测本地名
        if (Probe(name, type) is { } probed && Wd.Try(() => document.Styles[probed]) is { } found)
        {
            Remember(name, probed);
            return found;
        }

        // 英文版 Word 界面上显示成 "Grid Table 4 - Accent 1"，样式真正的名字没有 " - "
        var plain = DashedName().Replace(name, " ");
        return plain != name ? Lookup(plain, type) : null;
    }

    [System.Text.RegularExpressions.GeneratedRegex(@"\s+[-–]\s+")]
    private static partial System.Text.RegularExpressions.Regex DashedName();

    /// <summary>本地名（"标题 1"）→ 规范英文名（"heading 1"）；不是已知的内置样式时原样返回。</summary>
    public string EnglishName(string name)
    {
        if (Builtins.ContainsKey(name))
        {
            return name;
        }

        if (!LocalToEnglish.ContainsKey(name) && !s_builtinsLoaded)
        {
            LoadBuiltins();
        }

        return LocalToEnglish.TryGetValue(name, out var english) ? english : name;
    }

    /// <summary>给模型看的样式名：内置样式用英文名（Normal、Heading 1，和 read_document 一致），withLocal 时括号里带上本地名。</summary>
    public string Display(Word.Style style, bool withLocal = false)
    {
        var local = Wd.Try(() => style.NameLocal) ?? "";
        if (Wd.Try(() => style.BuiltIn) != true)
        {
            return local;
        }

        var english = StyleSheet.Display(EnglishName(local));
        return withLocal && !english.Equals(local, StringComparison.OrdinalIgnoreCase) ? $"{english} ({local})" : english;
    }

    /// <summary>一次性读出全部常用内置样式的本地名（约 100 次 COM 调用），之后本地名也能解析。</summary>
    private void LoadBuiltins()
    {
        s_builtinsLoaded = true;
        foreach (var (english, member) in Builtins)
        {
            if (Enum.TryParse<Word.WdBuiltinStyle>(member, out var builtin) && Wd.Try(() => document.Styles[builtin].NameLocal) is { } local)
            {
                Remember(english, local);
            }
        }
    }

    private static void Remember(string english, string local)
    {
        EnglishToLocal[english] = local;
        LocalToEnglish.TryAdd(local, english);
    }

    /// <summary>
    /// 在隐藏的临时文档里插入一段引用该英文名（只有名字、没有定义）的内容，看 Word 把它认成哪个内置样式，读出本地名。
    /// 不是内置样式时 Word 会建一个同名的自定义样式，此时返回 null。
    /// </summary>
    private string? Probe(string name, string type)
    {
        if (EnglishToLocal.TryGetValue(name, out var known))
        {
            return known;
        }

        var app = document.Application;
        Word.Document? scratch = null;
        try
        {
            scratch = app.Documents.Add(Visible: false);
            var w = Ns.W.NamespaceName;
            var escaped = System.Security.SecurityElement.Escape(name);
            var styleType = type is "table" or "character" ? type : "paragraph";
            var body = styleType switch
            {
                "table" => $"<w:tbl><w:tblPr><w:tblStyle w:val=\"Probe\"/></w:tblPr><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>",
                "character" => "<w:p><w:r><w:rPr><w:rStyle w:val=\"Probe\"/></w:rPr><w:t>x</w:t></w:r></w:p>",
                _ => "<w:p><w:pPr><w:pStyle w:val=\"Probe\"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>",
            };
            var styles = $"<w:styles xmlns:w=\"{w}\"><w:style w:type=\"{styleType}\" w:styleId=\"Probe\"><w:name w:val=\"{escaped}\"/></w:style></w:styles>";
            var package = new FlatOpc();
            package.AddXml("/_rels/.rels", "application/vnd.openxmlformats-package.relationships+xml", XDocument.Parse(
                $"<Relationships xmlns=\"{Ns.Rel.NamespaceName}\"><Relationship Id=\"rId1\" Type=\"{Ns.OfficeDocumentRel}\" Target=\"word/document.xml\"/></Relationships>"));
            package.AddXml(FlatOpc.DocumentPart, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                XDocument.Parse($"<w:document xmlns:w=\"{w}\"><w:body>{body}</w:body></w:document>"));
            package.AddXml("/word/_rels/document.xml.rels", "application/vnd.openxmlformats-package.relationships+xml", XDocument.Parse(
                $"<Relationships xmlns=\"{Ns.Rel.NamespaceName}\"><Relationship Id=\"rId1\" Type=\"{Ns.StylesRel}\" Target=\"styles.xml\"/></Relationships>"));
            package.AddXml("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", XDocument.Parse(styles));
            scratch.Content.InsertXML(package.ToXml());

            Word.Style? style = styleType switch
            {
                "table" => (Word.Style?)Wd.Try(() => scratch.Tables[1].get_Style()),
                "character" => (Word.Style?)Wd.Try(() => scratch.Paragraphs[1].Range.Characters[1].get_Style()),
                _ => (Word.Style?)Wd.Try(() => scratch.Paragraphs[1].get_Style()),
            };
            if (style == null || !style.BuiltIn)
            {
                return null;
            }

            var local = style.NameLocal;
            Remember(name, local);
            return local;
        }
        catch (COMException)
        {
            return null;
        }
        finally
        {
            Wd.Try(() =>
            {
                scratch?.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                return true;
            });
        }
    }
}
