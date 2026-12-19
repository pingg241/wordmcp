using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordMcp.Com;

/// <summary>com_invoke 路径里的一段：成员名和括号里的参数（JSON 字面量）。</summary>
internal sealed record PathSegment(string Name, JsonElement[] Args)
{
    /// <summary>解析 Name(arg, …).Name… 形式的路径。</summary>
    public static List<PathSegment> Parse(string path)
    {
        var segments = new List<PathSegment>();
        var i = 0;
        path = path.Trim();
        while (i < path.Length)
        {
            var start = i;
            while (i < path.Length && (char.IsLetterOrDigit(path[i]) || path[i] == '_'))
            {
                i++;
            }

            if (i == start)
            {
                throw new McpException($"Invalid path '{path}' at position {i}: expected a member name.");
            }

            var name = path[start..i];
            var args = Array.Empty<JsonElement>();
            if (i < path.Length && path[i] == '(')
            {
                var close = FindClosingParen(path, i);
                var inner = path[(i + 1)..close];
                try
                {
                    args = string.IsNullOrWhiteSpace(inner) ? [] : JsonDocument.Parse($"[{JsonLiterals(inner)}]").RootElement.EnumerateArray().Select(e => e.Clone()).ToArray();
                }
                catch (JsonException)
                {
                    throw new McpException($"Invalid arguments '({inner})' in path. Arguments are JSON literals: numbers, \"strings\", true/false, null; " +
                        "to pass another value or object, quote its path after '=', e.g. Range(\"=Paragraphs(3).Range.Start\", \"=Paragraphs(5).Range.End\").");
                }

                i = close + 1;
            }

            segments.Add(new PathSegment(name, args));
            if (i < path.Length)
            {
                if (path[i] != '.')
                {
                    throw new McpException($"Invalid path '{path}' at position {i}: expected '.'.");
                }

                i++;
            }
        }

        return segments;
    }

    /// <summary>[路径1, 路径2, …] 拆成各个路径（只在括号、引号外的逗号处拆）；不是这种写法时返回 null。</summary>
    public static List<string>? SplitList(string path)
    {
        path = path.Trim();
        if (path.Length < 2 || path[0] != '[' || path[^1] != ']')
        {
            return null;
        }

        var parts = new List<string>();
        var depth = 0;
        var inString = false;
        var start = 1;
        for (var i = 1; i < path.Length - 1; i++)
        {
            var c = path[i];
            if (inString)
            {
                if (c == '\\')
                {
                    i++;
                }
                else if (c == '"')
                {
                    inString = false;
                }
            }
            else if (c == '"')
            {
                inString = true;
            }
            else if (c == '(')
            {
                depth++;
            }
            else if (c == ')')
            {
                depth--;
            }
            else if (c == ',' && depth == 0)
            {
                parts.Add(path[start..i].Trim());
                start = i + 1;
            }
        }

        parts.Add(path[start..^1].Trim());
        return parts.Where(p => p.Length > 0).ToList();
    }

    /// <summary>VBA/Python 写法的 True、False、Nothing、None（引号外）换成 JSON 的 true、false、null。</summary>
    private static string JsonLiterals(string args) =>
        Regex.Replace(args, "\"(?:[^\"\\\\]|\\\\.)*\"|\\b(?:True|False|Nothing|None|Null)\\b", m => m.Value[0] == '"' ? m.Value
            : m.Value.ToLowerInvariant() switch { "true" => "true", "false" => "false", _ => "null" }, RegexOptions.IgnoreCase);

    private static int FindClosingParen(string path, int open)
    {
        var depth = 0;
        var inString = false;
        for (var i = open; i < path.Length; i++)
        {
            var c = path[i];
            if (inString)
            {
                if (c == '\\')
                {
                    i++;
                }
                else if (c == '"')
                {
                    inString = false;
                }
            }
            else if (c == '"')
            {
                inString = true;
            }
            else if (c == '(')
            {
                depth++;
            }
            else if (c == ')' && --depth == 0)
            {
                return i;
            }
        }

        throw new McpException($"Unbalanced parentheses in path '{path}'.");
    }
}
