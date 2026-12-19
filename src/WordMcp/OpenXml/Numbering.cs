using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace WordMcp.OpenXml;

/// <summary>
/// numbering.xml：判断列表是项目符号还是编号，并按文档顺序算出每个编号段落显示的标签（"1.2"、"第三章"、"(a)"）。
/// 覆盖常见规则：各级起始值、上级变化时下级重新计数、lvlRestart、startOverride、isLgl。
/// </summary>
internal sealed class Numbering
{
    private sealed record Level(string Format, string Text, int Start, int? Restart, bool Legal);

    private readonly Dictionary<string, string> _abstractOf = [];
    private readonly Dictionary<string, Dictionary<int, Level>> _abstractLevels = [];
    private readonly Dictionary<string, Dictionary<int, int>> _startOverrides = [];

    // 计数器按抽象编号共享：同一个 abstractNum 的不同 num 接着编（startOverride 的除外）
    private readonly Dictionary<string, int[]> _counters = [];
    private readonly HashSet<string> _overrideApplied = [];

    public Numbering(XDocument? numbering)
    {
        var root = numbering?.Root;
        if (root == null)
        {
            return;
        }

        foreach (var abs in root.Elements(Ns.W + "abstractNum"))
        {
            var id = abs.Val("abstractNumId");
            if (id != null)
            {
                _abstractLevels[id] = ReadLevels(abs.Elements(Ns.W + "lvl"));
            }
        }

        foreach (var num in root.Elements(Ns.W + "num"))
        {
            var numId = num.Val("numId");
            var abstractId = num.Element(Ns.W + "abstractNumId").Val();
            if (numId == null || abstractId == null)
            {
                continue;
            }

            _abstractOf[numId] = abstractId;
            foreach (var over in num.Elements(Ns.W + "lvlOverride"))
            {
                if (int.TryParse(over.Val("ilvl"), out var ilvl) && int.TryParse(over.Element(Ns.W + "startOverride").Val(), out var start))
                {
                    (_startOverrides.TryGetValue(numId, out var map) ? map : _startOverrides[numId] = [])[ilvl] = start;
                }
            }
        }
    }

    private static Dictionary<int, Level> ReadLevels(IEnumerable<XElement> levels)
    {
        var result = new Dictionary<int, Level>();
        foreach (var lvl in levels)
        {
            if (!int.TryParse(lvl.Val("ilvl"), out var ilvl))
            {
                continue;
            }

            result[ilvl] = new Level(
                lvl.Element(Ns.W + "numFmt").Val() ?? "decimal",
                lvl.Element(Ns.W + "lvlText").Val() ?? "",
                int.TryParse(lvl.Element(Ns.W + "start").Val(), out var start) ? start : 0,
                int.TryParse(lvl.Element(Ns.W + "lvlRestart").Val(), out var restart) ? restart : null,
                lvl.Element(Ns.W + "isLgl") != null);
        }

        return result;
    }

    private Level? LevelOf(string numId, int ilvl) =>
        _abstractOf.TryGetValue(numId, out var abs) && _abstractLevels.TryGetValue(abs, out var levels) && levels.TryGetValue(ilvl, out var level)
            ? level
            : null;

    public bool IsBullet(string numId, int ilvl) => LevelOf(numId, ilvl)?.Format == "bullet";

    /// <summary>numId 为 0 表示"取消编号"。</summary>
    public bool Exists(string numId) => numId != "0" && _abstractOf.ContainsKey(numId);

    /// <summary>按文档顺序调用：推进计数器并返回这一段显示的编号标签；项目符号返回符号本身。</summary>
    public string Next(string numId, int ilvl)
    {
        if (!_abstractOf.TryGetValue(numId, out var abs) || !_abstractLevels.TryGetValue(abs, out var levels))
        {
            return "";
        }

        var counters = _counters.TryGetValue(abs, out var c) ? c : _counters[abs] = Enumerable.Repeat(int.MinValue, 9).ToArray();
        if (_startOverrides.TryGetValue(numId, out var overrides) && _overrideApplied.Add(numId))
        {
            for (var i = 0; i < 9; i++)
            {
                counters[i] = int.MinValue;
            }

            foreach (var (level, start) in overrides)
            {
                counters[level] = start - 1;
            }
        }

        ilvl = Math.Clamp(ilvl, 0, 8);
        var current = levels.GetValueOrDefault(ilvl);
        counters[ilvl] = counters[ilvl] == int.MinValue ? (current?.Start ?? 1) : counters[ilvl] + 1;
        for (var deeper = ilvl + 1; deeper < 9; deeper++)
        {
            // lvlRestart=0 表示从不重新计数；其余情况上级（或指定级别）一变就重来
            var restart = levels.GetValueOrDefault(deeper)?.Restart;
            if (restart != 0 && (restart == null || restart - 1 <= ilvl))
            {
                counters[deeper] = int.MinValue;
            }
        }

        if (current == null)
        {
            return "";
        }

        if (current.Format == "bullet")
        {
            return current.Text;
        }

        var label = new StringBuilder();
        var text = current.Text;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '%' && i + 1 < text.Length && text[i + 1] is >= '1' and <= '9')
            {
                var level = text[i + 1] - '1';
                var definition = levels.GetValueOrDefault(level);
                var value = counters[level] == int.MinValue ? (definition?.Start ?? 1) : counters[level];
                label.Append(FormatNumber(value, current.Legal && level != ilvl ? "decimal" : definition?.Format ?? "decimal"));
                i++;
            }
            else
            {
                label.Append(text[i]);
            }
        }

        return label.ToString();
    }

    public static string FormatNumber(int value, string format) => format switch
    {
        "decimal" => value.ToString(CultureInfo.InvariantCulture),
        "decimalZero" => value.ToString("00", CultureInfo.InvariantCulture),
        "upperRoman" => Roman(value),
        "lowerRoman" => Roman(value).ToLowerInvariant(),
        "upperLetter" => Letters(value),
        "lowerLetter" => Letters(value).ToLowerInvariant(),
        "ordinal" => value + "th",
        "decimalEnclosedCircle" or "decimalEnclosedCircleChinese" => value is >= 1 and <= 20 ? ((char)('①' + value - 1)).ToString() : value.ToString(CultureInfo.InvariantCulture),
        "decimalEnclosedParen" => $"({value})",
        "chineseCounting" or "chineseCountingThousand" or "chineseLegalSimplified" or "ideographDigital" or "japaneseCounting" =>
            Chinese(value, format == "chineseLegalSimplified"),
        "ideographTraditional" => value is >= 1 and <= 10 ? "甲乙丙丁戊己庚辛壬癸"[value - 1].ToString() : value.ToString(CultureInfo.InvariantCulture),
        "ideographZodiac" => value is >= 1 and <= 12 ? "子丑寅卯辰巳午未申酉戌亥"[value - 1].ToString() : value.ToString(CultureInfo.InvariantCulture),
        "none" => "",
        _ => value.ToString(CultureInfo.InvariantCulture),
    };

    private static string Roman(int value)
    {
        if (value <= 0 || value >= 4000)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }

        (int, string)[] table = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")];
        var result = new StringBuilder();
        foreach (var (amount, symbol) in table)
        {
            while (value >= amount)
            {
                result.Append(symbol);
                value -= amount;
            }
        }

        return result.ToString();
    }

    // Word 的字母编号：a…z，然后 aa…zz、aaa…
    private static string Letters(int value)
    {
        if (value <= 0)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }

        var letter = (char)('A' + (value - 1) % 26);
        return new string(letter, (value - 1) / 26 + 1);
    }

    private static string Chinese(int value, bool legal)
    {
        var digits = legal ? "零壹贰叁肆伍陆柒捌玖" : "零一二三四五六七八九";
        var units = legal ? new[] { "", "拾", "佰", "仟" } : ["", "十", "百", "千"];
        if (value <= 0 || value >= 10000)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }

        var text = value.ToString(CultureInfo.InvariantCulture);
        var result = new StringBuilder();
        var zero = false;
        for (var i = 0; i < text.Length; i++)
        {
            var digit = text[i] - '0';
            var unit = units[text.Length - 1 - i];
            if (digit == 0)
            {
                zero = result.Length > 0;
                continue;
            }

            if (zero)
            {
                result.Append(digits[0]);
                zero = false;
            }

            // 10–19 读作"十一"而不是"一十一"
            if (!(digit == 1 && unit is "十" && result.Length == 0))
            {
                result.Append(digits[digit]);
            }

            result.Append(unit);
        }

        return result.ToString();
    }
}
