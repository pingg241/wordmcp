using System.Text.Json;
using ModelContextProtocol.Server;
using WordMcp.Com;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class ComTools(WordSession word)
{
    [McpServerTool(Name = "com_invoke", Destructive = true)]
    [Description(
        "Escape hatch to the full Word object model (same API as VBA) for anything the other tools don't cover. " +
        "Paths start from the current document, or from 'Application' / 'Selection'; arguments are JSON literals, e.g. " +
        "'Paragraphs(3).Range.ParagraphFormat.LineSpacing', 'Sections(1).PageSetup.Orientation', 'Tables(1).Cell(2,3).Shading.BackgroundPatternColor', " +
        "'Application.Options.CheckSpellingAsYouType', 'Range(0,10).InsertBefore(\"Hi \")'. " +
        "action get evaluates the path (methods in it are called) and returns the value or a summary of the object; " +
        "set assigns value to the last property; members lists an object's properties (with current values) and methods. " +
        "A string argument or value starting with '=' is a path to an object, e.g. \"=Styles(\\\"标题 1\\\")\". " +
        "null skips an optional argument. Word colors are BGR integers (0xBBGGRR). Members that run macros or quit Word are blocked.")]
    public Task<string> ComInvoke(
        [Description("Object model path; for get also a list of paths in brackets: [Paragraphs(2).SpaceBefore, Paragraphs(2).Alignment].")] string path,
        [Description("get | set | members")] string action = "get",
        [Description("For set: the new value (number, string, boolean, or \"=path\" to an object).")] JsonElement? value = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(app =>
        {
            if (app == null)
            {
                throw new McpException("Word is not running.");
            }

            var invoker = new ComInvoker(app, () => word.Resolve(document));

            // 模型常一次查几个值：[Paragraphs(2).SpaceBefore, Paragraphs(2).Alignment]，逐个求值，单个出错不影响其它
            if (action.Equals("get", StringComparison.OrdinalIgnoreCase) && PathSegment.SplitList(path) is { } paths)
            {
                return Json.Serialize(new
                {
                    results = paths.Select(p =>
                    {
                        try
                        {
                            return new { path = p, result = invoker.Get(p), error = (string?)null };
                        }
                        catch (Exception e) when (e is not OperationCanceledException)
                        {
                            return new { path = p, result = (object?)null, error = (string?)e.Message };
                        }
                    }).ToList(),
                });
            }

            object? result = action.ToLowerInvariant() switch
            {
                "get" or "call" => invoker.Get(path),
                "set" => invoker.Set(path, value ?? throw new McpException("set needs a value.")),
                "members" => invoker.Members(path),
                _ => throw new McpException($"Unknown action '{action}'. Use get, set or members."),
            };
            return Json.Serialize(new { path, result });
        }, cancellationToken);
}
