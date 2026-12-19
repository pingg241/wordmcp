using System.Drawing.Text;
using System.Text.RegularExpressions;

namespace WordMcp;

/// <summary>
/// 本机装了哪些字体。字体没装时 Word 照样记下名字、显示时悄悄换成别的字体，模型从结果里看不出来，所以设字体的工具在结果里提示一句。
/// 同一个字体有英文名和中文名（SimSun / 宋体），两种都收。
/// </summary>
internal static partial class Fonts
{
    private static readonly int[] Languages = [0x0409, 0x0804, 0x0404, 0x0411, 0x0412];

    private static readonly Lazy<HashSet<string>> Installed = new(() =>
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using var collection = new InstalledFontCollection();
        foreach (var family in collection.Families)
        {
            names.Add(family.Name);
            foreach (var language in Languages)
            {
                try
                {
                    names.Add(family.GetName(language));
                }
                catch (ArgumentException)
                {
                }
            }
        }

        return names;
    });

    /// <summary>没装的字体给一句提示（前面带空格，直接接在结果后面）；都装了返回空字符串。主题字体（+Body 之类）不查。</summary>
    public static string Note(params string?[] fonts)
    {
        HashSet<string> installed;
        try
        {
            installed = Installed.Value;
        }
        catch (Exception e) when (e is TypeInitializationException or PlatformNotSupportedException or InvalidOperationException)
        {
            return "";
        }

        var missing = fonts
            .Where(f => !string.IsNullOrWhiteSpace(f))
            .Select(f => f!.Trim())
            .Where(f => !f.StartsWith('+') && !installed.Contains(f))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        return missing.Count == 0
            ? ""
            : $" Note: font {string.Join(", ", missing.Select(m => $"'{m}'"))} is not installed on this computer; Word displays a substitute. " +
              "Use an installed font (e.g. 宋体, 仿宋, 楷体, 黑体, Times New Roman) unless the file is meant for another machine.";
    }

    /// <summary>markdown 里写到的字体：font="…"、eafont=…。</summary>
    public static string NoteForMarkdown(string markdown) =>
        Note(FontAttribute().Matches(markdown).Select(m => m.Groups["q"].Success ? m.Groups["q"].Value : m.Groups["s"].Success ? m.Groups["s"].Value : m.Groups["u"].Value).ToArray());

    [GeneratedRegex(@"\b(?:font|eafont)=(?:""(?<q>[^""]+)""|'(?<s>[^']+)'|(?<u>[^\s}""']+))")]
    private static partial Regex FontAttribute();
}
