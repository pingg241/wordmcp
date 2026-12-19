using System.Text;
using System.Xml.Linq;

namespace WordMcp.OpenXml;

/// <summary>
/// OMML（Word 公式）→ LaTeX。覆盖 Word 公式编辑器能做出的结构；生成的写法 Word 的 LaTeX 输入格式能原样建回公式。
/// Unicode 符号（α、≤、→……）原样保留：Word 的 LaTeX 解析接受它们，读起来也更短。
/// </summary>
internal static class OmmlToLatex
{
    private static readonly XNamespace M = Ns.M;

    private static readonly Dictionary<string, string> NaryOperators = new()
    {
        ["∑"] = @"\sum", ["∏"] = @"\prod", ["∐"] = @"\coprod", ["∫"] = @"\int", ["∬"] = @"\iint", ["∭"] = @"\iiint",
        ["∮"] = @"\oint", ["⋃"] = @"\bigcup", ["⋂"] = @"\bigcap", ["⋁"] = @"\bigvee", ["⋀"] = @"\bigwedge",
    };

    private static readonly Dictionary<string, string> Accents = new()
    {
        ["̂"] = @"\hat", ["̃"] = @"\tilde", ["̇"] = @"\dot", ["̈"] = @"\ddot", ["̄"] = @"\bar",
        ["̅"] = @"\bar", ["⃗"] = @"\vec", ["̆"] = @"\breve", ["̌"] = @"\check", ["́"] = @"\acute",
        ["̀"] = @"\grave",
    };

    private static readonly Dictionary<string, string> Delimiters = new()
    {
        ["{"] = @"\{", ["}"] = @"\}", ["‖"] = @"\|", ["⟨"] = @"\langle", ["⟩"] = @"\rangle", ["〈"] = @"\langle", ["〉"] = @"\rangle",
        ["⌈"] = @"\lceil", ["⌉"] = @"\rceil", ["⌊"] = @"\lfloor", ["⌋"] = @"\rfloor", [""] = ".",
    };

    private static readonly HashSet<string> Functions =
    [
        "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "coth",
        "log", "ln", "lg", "exp", "lim", "max", "min", "sup", "inf", "det", "gcd", "deg", "dim", "ker", "arg", "Pr", "hom",
    ];

    /// <summary>m:oMath 或 m:oMathPara → LaTeX；公式段落里的多行用 \\ 连接。</summary>
    public static string Convert(XElement math)
    {
        if (math.Name == M + "oMathPara")
        {
            return string.Join(@" \\ ", math.Elements(M + "oMath").Select(Convert));
        }

        return Children(math).Trim();
    }

    /// <summary>
    /// Word 的编号公式：公式数组里只有一行，"#" 隔开公式和编号（E=mc^2#(1)）。拆成公式和编号，读回写成 $$…$$ (1)；
    /// 不是这种结构时 Number 为 null。
    /// </summary>
    public static (string Latex, string? Number) ConvertNumbered(XElement math)
    {
        var maths = math.Name == M + "oMathPara" ? math.Elements(M + "oMath").ToList() : [math];
        if (maths is not [var single] ||
            single.Elements().Where(e => !e.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)).ToList() is not [var array] ||
            array.Name != M + "eqArr" || array.Elements(M + "e").ToList() is not [var row])
        {
            return (Convert(math), null);
        }

        var nodes = row.Elements().ToList();
        var hash = nodes.FindIndex(n => n.Name == M + "r" && string.Concat(n.Elements(M + "t").Select(t => t.Value)) == "#");
        if (hash < 0)
        {
            return (Convert(math), null);
        }

        var formula = Children(new XElement(M + "e", nodes.Take(hash).Select(n => new XElement(n)))).Trim();
        var number = new StringBuilder();
        foreach (var node in nodes.Skip(hash + 1))
        {
            if (node.Name == M + "d")
            {
                var pr = node.Element(M + "dPr");
                number.Append(pr?.Element(M + "begChr")?.Attribute(M + "val")?.Value ?? "(")
                    .Append(string.Concat(node.Descendants(M + "t").Select(t => t.Value)))
                    .Append(pr?.Element(M + "endChr")?.Attribute(M + "val")?.Value ?? ")");
            }
            else
            {
                number.Append(string.Concat(node.Descendants(M + "t").Select(t => t.Value)));
            }
        }

        return (formula, number.ToString().Trim());
    }

    private static string Children(XElement element)
    {
        var text = new StringBuilder();
        foreach (var child in element.Elements())
        {
            Append(text, Node(child));
        }

        return text.ToString();
    }

    // 控制序列后面紧跟字母时补一个空格，免得 \alpha 和 x 粘成 \alphax
    private static void Append(StringBuilder text, string piece)
    {
        if (piece.Length == 0)
        {
            return;
        }

        if (text.Length > 0 && char.IsLetter(piece[0]) && EndsWithControlWord(text))
        {
            text.Append(' ');
        }

        text.Append(piece);
    }

    private static bool EndsWithControlWord(StringBuilder text)
    {
        var i = text.Length - 1;
        while (i >= 0 && char.IsLetter(text[i]))
        {
            i--;
        }

        return i >= 0 && i < text.Length - 1 && text[i] == '\\';
    }

    private static string Arg(XElement? parent, string name) => parent?.Element(M + name) is { } e ? Children(e).Trim() : "";

    private static string Group(string content) => content.Length == 1 ? content : $"{{{content}}}";

    private static string Chr(XElement? pr, string fallback) => pr?.Element(M + "chr")?.Attribute(M + "val")?.Value ?? fallback;

    private static string Node(XElement node)
    {
        var name = node.Name;
        if (name == M + "r")
        {
            return Run(node);
        }

        if (name == M + "f")
        {
            var type = node.Element(M + "fPr")?.Element(M + "type")?.Attribute(M + "val")?.Value;
            var num = Arg(node, "num");
            var den = Arg(node, "den");
            return type switch
            {
                "lin" => $"{Group(num)}/{Group(den)}",
                "noBar" => $"{{{num} \\atop {den}}}",
                _ => $@"\frac{{{num}}}{{{den}}}",
            };
        }

        if (name == M + "sSup")
        {
            return $"{Base(node)}^{Group(Arg(node, "sup"))}";
        }

        if (name == M + "sSub")
        {
            return $"{Base(node)}_{Group(Arg(node, "sub"))}";
        }

        if (name == M + "sSubSup")
        {
            return $"{Base(node)}_{Group(Arg(node, "sub"))}^{Group(Arg(node, "sup"))}";
        }

        if (name == M + "sPre")
        {
            return $"{{}}_{Group(Arg(node, "sub"))}^{Group(Arg(node, "sup"))}{Base(node)}";
        }

        if (name == M + "rad")
        {
            var hide = node.Element(M + "radPr")?.Element(M + "degHide")?.Attribute(M + "val")?.Value is "1" or "on" or "true";
            var degree = Arg(node, "deg");
            return hide || degree.Length == 0 ? $@"\sqrt{{{Arg(node, "e")}}}" : $@"\sqrt[{degree}]{{{Arg(node, "e")}}}";
        }

        if (name == M + "nary")
        {
            var pr = node.Element(M + "naryPr");
            var chr = Chr(pr, "∫");
            var op = NaryOperators.GetValueOrDefault(chr, chr);
            var sub = Arg(node, "sub");
            var sup = Arg(node, "sup");
            var result = new StringBuilder(op);
            if (sub.Length > 0)
            {
                result.Append('_').Append(Group(sub));
            }

            if (sup.Length > 0)
            {
                result.Append('^').Append(Group(sup));
            }

            var body = Arg(node, "e");
            return body.Length > 0 ? $"{result} {body}" : result.ToString();
        }

        if (name == M + "d")
        {
            var pr = node.Element(M + "dPr");
            var begin = pr?.Element(M + "begChr")?.Attribute(M + "val")?.Value ?? "(";
            var end = pr?.Element(M + "endChr")?.Attribute(M + "val")?.Value ?? ")";
            var separator = pr?.Element(M + "sepChr")?.Attribute(M + "val")?.Value ?? "|";
            var inner = string.Join(separator == "|" ? @" \mid " : separator, node.Elements(M + "e").Select(e => Children(e).Trim()));
            return $@"\left{Delimiter(begin)}{inner}\right{Delimiter(end)}";
        }

        if (name == M + "func")
        {
            var function = Arg(node, "fName");
            var body = Arg(node, "e");
            return $"{(Functions.Contains(function) ? "\\" + function : function)} {body}";
        }

        if (name == M + "acc")
        {
            var chr = Chr(node.Element(M + "accPr"), "̂");
            return $"{Accents.GetValueOrDefault(chr, @"\hat")}{{{Arg(node, "e")}}}";
        }

        if (name == M + "bar")
        {
            var top = node.Element(M + "barPr")?.Element(M + "pos")?.Attribute(M + "val")?.Value == "top";
            return $"{(top ? @"\overline" : @"\underline")}{{{Arg(node, "e")}}}";
        }

        if (name == M + "limLow")
        {
            var body = Arg(node, "e");
            var limit = Arg(node, "lim");
            return Functions.Contains(body) ? $@"\{body}_{Group(limit)}" : $@"\underset{{{limit}}}{{{body}}}";
        }

        if (name == M + "limUpp")
        {
            return $@"\overset{{{Arg(node, "lim")}}}{{{Arg(node, "e")}}}";
        }

        if (name == M + "groupChr")
        {
            var pr = node.Element(M + "groupChrPr");
            var chr = Chr(pr, "⏟");
            var body = Arg(node, "e");
            return chr switch
            {
                "⏟" => $@"\underbrace{{{body}}}",
                "⏞" => $@"\overbrace{{{body}}}",
                _ => pr?.Element(M + "pos")?.Attribute(M + "val")?.Value == "top" ? $@"\overset{{{chr}}}{{{body}}}" : $@"\underset{{{chr}}}{{{body}}}",
            };
        }

        if (name == M + "m")
        {
            var rows = node.Elements(M + "mr").Select(row => string.Join(" & ", row.Elements(M + "e").Select(e => Children(e).Trim())));
            return $@"\begin{{matrix}}{string.Join(@" \\ ", rows)}\end{{matrix}}";
        }

        if (name == M + "eqArr")
        {
            var rows = node.Elements(M + "e").Select(e => Children(e).Trim());
            return $@"\begin{{matrix}}{string.Join(@" \\ ", rows)}\end{{matrix}}";
        }

        if (name == M + "borderBox")
        {
            return $@"\boxed{{{Arg(node, "e")}}}";
        }

        if (name == M + "box" || name == M + "phant")
        {
            return Arg(node, "e");
        }

        // 属性节点（*Pr、ctrlPr）和不认识的元素：只保留里面的文字
        return name.LocalName.EndsWith("Pr", StringComparison.Ordinal) ? "" : Children(node);
    }

    // 上下标的底数是多个符号时加花括号，保证 Word 建回来时作用范围不变
    private static string Base(XElement node)
    {
        var body = Arg(node, "e");
        return body.Length <= 1 || body.StartsWith(@"\left", StringComparison.Ordinal) && body.EndsWith(')') ? body : $"{{{body}}}";
    }

    private static string Delimiter(string chr) => Delimiters.TryGetValue(chr, out var latex) ? latex : chr;

    private static string Run(XElement run)
    {
        var text = string.Concat(run.Elements(M + "t").Select(t => t.Value));
        var normal = run.Element(M + "rPr")?.Element(M + "nor") != null;
        if (normal)
        {
            return $@"\text{{{text}}}";
        }

        var result = new StringBuilder();
        foreach (var c in text)
        {
            result.Append(c switch
            {
                '{' => @"\{",
                '}' => @"\}",
                '%' => @"\%",
                '#' => @"\#",
                '&' => @"\&",
                ' ' => " ",
                _ => c.ToString(),
            });
        }

        // 字母字体：m:scr 是花体 / 黑板粗体 / 哥特体，m:sty 是粗体、正体
        var rPr = run.Element(M + "rPr");
        var font = rPr?.Element(M + "scr")?.Attribute(M + "val")?.Value switch
        {
            "script" => @"\mathcal",
            "double-struck" => @"\mathbb",
            "fraktur" => @"\mathfrak",
            "sans-serif" => @"\mathsf",
            "monospace" => @"\mathtt",
            _ => null,
        } ?? rPr?.Element(M + "sty")?.Attribute(M + "val")?.Value switch
        {
            "b" => @"\mathbf",
            "p" when text.Length > 1 && text.All(char.IsLetter) && !Functions.Contains(text) => @"\mathrm",
            _ => null,
        };
        return font != null && text.Length > 0 ? $"{font}{{{result}}}" : result.ToString();
    }
}
