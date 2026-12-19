using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace WordMcp;

/// <summary>
/// 工具调用前检查参数名。MCP SDK 会默默丢掉不认识的参数，模型以为设上了（比如把 shading 写成 fill），结果什么都没变，
/// 所以在这里直接报错并给出最接近的参数名。
/// </summary>
internal static class ArgumentCheck
{
    // 模型常用的别名 → 本服务器的参数名（只在该工具确实有这个参数时才提示）
    private static readonly Dictionary<string, string[]> Synonyms = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fill"] = ["shading", "fillColor", "background"],
        ["background"] = ["shading", "fillColor"],
        ["backgroundColor"] = ["shading", "fillColor"],
        ["bgColor"] = ["shading", "fillColor"],
        ["alignment"] = ["align", "textAlign"],
        ["horizontalAlign"] = ["textAlign", "align"],
        ["fontName"] = ["font"],
        ["fontFamily"] = ["font"],
        ["fontColor"] = ["color"],
        ["textColor"] = ["color"],
        ["fontSize"] = ["size"],
        ["size"] = ["fontSize"],
        ["border"] = ["borders"],
        ["text"] = ["markdown"],
        ["content"] = ["markdown"],
        ["location"] = ["at"],
        ["at"] = ["location"],
        ["position"] = ["at"],
        ["doc"] = ["document"],
        ["name"] = ["document"],
        ["tableIndex"] = ["table"],
        ["index"] = ["table"],
    };

    public static McpRequestFilter<CallToolRequestParams, CallToolResult> Filter =>
        next => async (context, cancellationToken) =>
        {
            var renamed = new List<string>();
            if (context.Params is { Arguments: { Count: > 0 } arguments } request && Find(context, request.Name) is { } tool)
            {
                // 意思明确的别名（只差大小写，或同义词表里的 fill → shading、fontColor → color）直接改名照办，省得模型重试一次
                var known = Known(tool);
                foreach (var name in arguments.Keys.Where(k => known != null && !known.Contains(k)).ToList())
                {
                    if (Alias(name, known!) is { } alias && !arguments.ContainsKey(alias))
                    {
                        arguments[alias] = arguments[name];
                        arguments.Remove(name);
                        renamed.Add($"'{name}' as '{alias}'");
                    }
                }

                if (Unknown(tool, arguments.Keys) is { } error)
                {
                    return new CallToolResult { IsError = true, Content = [new TextContentBlock { Text = error }] };
                }
            }

            var result = await next(context, cancellationToken);
            if (renamed.Count > 0)
            {
                result.Content.Add(new TextContentBlock { Text = $"(Read {string.Join(", ", renamed)}; use the exact parameter names next time.)" });
            }

            return result;
        };

    private static List<string>? Known(Tool tool) =>
        tool.InputSchema.ValueKind == JsonValueKind.Object && tool.InputSchema.TryGetProperty("properties", out var properties) &&
        properties.ValueKind == JsonValueKind.Object
            ? properties.EnumerateObject().Select(p => p.Name).ToList()
            : null;

    /// <summary>只差大小写，或同义词表里该工具确实有的参数；拼写相近的不算（可能猜错）。</summary>
    private static string? Alias(string name, List<string> known) =>
        known.FirstOrDefault(k => k.Equals(name, StringComparison.OrdinalIgnoreCase)) ??
        (Synonyms.TryGetValue(name, out var aliases) ? aliases.FirstOrDefault(a => known.Contains(a, StringComparer.Ordinal)) : null);

    private static Tool? Find(RequestContext<CallToolRequestParams> context, string name)
    {
        if (context.MatchedPrimitive is McpServerTool matched)
        {
            return matched.ProtocolTool;
        }

        var tools = context.Server.ServerOptions.ToolCollection;
        return tools != null && tools.TryGetPrimitive(name, out var tool) ? tool.ProtocolTool : null;
    }

    internal static string? Unknown(Tool tool, IEnumerable<string> given)
    {
        if (tool.InputSchema.ValueKind != JsonValueKind.Object ||
            !tool.InputSchema.TryGetProperty("properties", out var properties) || properties.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        var known = properties.EnumerateObject().Select(p => p.Name).ToList();
        var unknown = given.Where(g => !known.Contains(g, StringComparer.Ordinal)).ToList();
        if (unknown.Count == 0)
        {
            return null;
        }

        var hints = unknown.Select(u => Suggest(u, known) is { } s ? $"'{u}' (did you mean '{s}'?)" : $"'{u}'");
        return $"{tool.Name} has no parameter {string.Join(", ", hints)}; nothing was changed. " +
               $"Its parameters: {string.Join(", ", known)}.";
    }

    private static string? Suggest(string name, List<string> known)
    {
        var exact = known.FirstOrDefault(k => k.Equals(name, StringComparison.OrdinalIgnoreCase));
        if (exact != null)
        {
            return exact;
        }

        if (Synonyms.TryGetValue(name, out var aliases) && aliases.FirstOrDefault(a => known.Contains(a, StringComparer.Ordinal)) is { } alias)
        {
            return alias;
        }

        var best = known.Select(k => (Name: k, Distance: Distance(name.ToLowerInvariant(), k.ToLowerInvariant()))).MinBy(k => k.Distance);
        return best.Name != null && best.Distance <= Math.Max(2, name.Length / 3) ? best.Name : null;
    }

    private static int Distance(string a, string b)
    {
        var row = Enumerable.Range(0, b.Length + 1).ToArray();
        for (var i = 1; i <= a.Length; i++)
        {
            var previous = row[0];
            row[0] = i;
            for (var j = 1; j <= b.Length; j++)
            {
                var current = row[j];
                row[j] = Math.Min(Math.Min(row[j] + 1, row[j - 1] + 1), previous + (a[i - 1] == b[j - 1] ? 0 : 1));
                previous = current;
            }
        }

        return row[b.Length];
    }
}
