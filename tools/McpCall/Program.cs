using System.Diagnostics;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

// 开发用的 MCP 客户端：启动 WordMcp.exe，按脚本顺序调用工具，打印结果，图片存到输出目录。
// 用法：McpCall <server.exe> <script.txt> [输出目录] [--keep]
// 脚本每个调用以 "tool_name" 一行开头，后面若干行是 JSON 参数（可省略），调用之间空一行；# 开头的行是注释。
// 脚本里 create_document 新建的文档，结束时还开着的不保存关掉，免得测试窗口越积越多；--keep 留着它们看。

var keep = args.Contains("--keep");
args = args.Where(a => a != "--keep").ToArray();
if (args.Length < 2)
{
    Console.Error.WriteLine("usage: McpCall <server.exe> <script.txt> [outDir] [--keep]");
    return 2;
}

Console.OutputEncoding = System.Text.Encoding.UTF8;
var outDir = args.Length > 2 ? args[2] : Path.Combine(Path.GetTempPath(), "mcpcall");
Directory.CreateDirectory(outDir);
var calls = ParseScript(File.ReadAllText(args[1]));

var transport = new StdioClientTransport(new StdioClientTransportOptions { Name = "wordmcp", Command = args[0] });
await using var client = await McpClient.CreateAsync(transport);

var failures = 0;
var counter = 0;
var created = new List<string>();
foreach (var (tool, json) in calls)
{
    var arguments = json.Length == 0
        ? new Dictionary<string, object?>()
        : JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(json)!.ToDictionary(kv => kv.Key, kv => (object?)kv.Value);
    Console.WriteLine($"=== {tool} {(json.Length > 0 ? json.Replace("\n", " ") : "")}");
    var watch = Stopwatch.StartNew();
    try
    {
        var result = await client.CallToolAsync(tool, arguments);
        watch.Stop();
        foreach (var block in result.Content)
        {
            switch (block)
            {
                case TextContentBlock text:
                    Console.WriteLine(text.Text);
                    if (tool == "create_document" && Regex.Match(text.Text, @"^Created (.+)\.$") is { Success: true } match)
                    {
                        created.Add(match.Groups[1].Value);
                    }

                    break;
                case ImageContentBlock image:
                    var file = Path.Combine(outDir, $"{++counter:00}-{tool}.png");
                    await File.WriteAllBytesAsync(file, image.DecodedData.ToArray());
                    Console.WriteLine($"[image saved to {file}]");
                    break;
            }
        }

        if (result.IsError == true)
        {
            failures++;
            Console.WriteLine("(error)");
        }
    }
    catch (Exception ex)
    {
        failures++;
        Console.WriteLine($"EXCEPTION: {ex.Message}");
    }

    Console.WriteLine($"--- {watch.ElapsedMilliseconds} ms\n");
}

if (!keep)
{
    foreach (var name in created)
    {
        try
        {
            // 脚本自己关过的会报找不到，不算错
            var result = await client.CallToolAsync("close_document", new Dictionary<string, object?> { ["document"] = name, ["discard"] = true });
            if (result.IsError != true)
            {
                Console.WriteLine($"(closed {name}, created by the script)");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Could not close {name}: {ex.Message}");
        }
    }
}

return failures == 0 ? 0 : 1;

static List<(string Tool, string Json)> ParseScript(string script)
{
    var calls = new List<(string, string)>();
    var blocks = script.Replace("\r\n", "\n").Split("\n\n", StringSplitOptions.RemoveEmptyEntries);
    foreach (var block in blocks)
    {
        var lines = block.Split('\n').Where(l => !l.TrimStart().StartsWith('#')).ToList();
        if (lines.Count == 0 || lines[0].Trim().Length == 0)
        {
            continue;
        }

        calls.Add((lines[0].Trim(), string.Join('\n', lines.Skip(1)).Trim()));
    }

    return calls;
}
