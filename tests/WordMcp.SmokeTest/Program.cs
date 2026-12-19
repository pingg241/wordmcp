using System.Diagnostics;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

// 端到端冒烟测试：像 MCP 客户端那样启动 WordMcp.exe，逐个调用工具并检查输出。
// 会在 Word 里新建文档，结束时不保存关闭；渲染图和导出的文件写到仓库的 artifacts/ 目录。不会动用户已打开的文档。
// 用法：dotnet run --project tests/WordMcp.SmokeTest [WordMcp.exe 路径]

Console.OutputEncoding = Encoding.UTF8;
var root = FindRepoRoot();
var serverExe = args.Length > 0
    ? Path.GetFullPath(args[0])
    : Path.Combine(root, "src", "WordMcp", "bin", "Debug", "net8.0-windows10.0.19041.0", "WordMcp.exe");
var outDir = Path.Combine(root, "artifacts", "smoke");
Directory.CreateDirectory(outDir);
if (!File.Exists(serverExe))
{
    Console.Error.WriteLine($"Server not found: {serverExe}. Build src/WordMcp first.");
    return 1;
}

var transport = new StdioClientTransport(new StdioClientTransportOptions { Name = "wordmcp", Command = serverExe });
await using var client = await McpClient.CreateAsync(transport);
var tools = await client.ListToolsAsync();
Console.WriteLine($"{tools.Count} tools: {string.Join(", ", tools.Select(t => t.Name))}\n");

var failures = 0;
var printOptions = new JsonSerializerOptions { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
var excelBefore = Process.GetProcessesByName("EXCEL").Length;
var images = 0;

// expect: 输出里必须包含的片段，用来断言工具行为而不只是"没报错"
async Task<string> Call(string tool, Dictionary<string, object?>? arguments = null, bool expectError = false, params string[] expect)
{
    var watch = Stopwatch.StartNew();
    var result = await client.CallToolAsync(tool, arguments ?? []);
    watch.Stop();
    var texts = new List<string>();
    foreach (var block in result.Content)
    {
        switch (block)
        {
            case TextContentBlock text:
                texts.Add(text.Text);
                break;
            case ImageContentBlock image:
                var file = Path.Combine(outDir, $"{++images:00}-{tool}.png");
                await File.WriteAllBytesAsync(file, image.DecodedData.ToArray());
                texts.Add($"[image saved to {file}]");
                break;
        }
    }

    var output = string.Join("\n", texts);
    var missing = expect.Where(e => !output.Contains(e, StringComparison.Ordinal)).ToList();
    var failed = (result.IsError ?? false) != expectError || missing.Count > 0;
    if (failed)
    {
        failures++;
    }

    var shown = !failed && output.Length > 400 ? output[..400] + "…" : output;
    Console.WriteLine($"{(failed ? "FAIL" : "ok  ")} {tool} {(arguments == null ? "" : Truncate(JsonSerializer.Serialize(arguments, printOptions), 200))} ({watch.ElapsedMilliseconds} ms)");
    if (missing.Count > 0)
    {
        Console.WriteLine($"     missing: {string.Join(" | ", missing)}");
    }

    Console.WriteLine($"     {shown.Replace("\n", "\n     ")}\n");
    return output;
}

void Check(bool condition, string what)
{
    if (!condition)
    {
        failures++;
    }

    Console.WriteLine($"{(condition ? "ok  " : "FAIL")} check: {what}\n");
}

static JsonElement J(object value) => JsonSerializer.SerializeToElement(value);

Check(tools.Count >= 45, $"at least 45 tools ({tools.Count})");

// ---------- 文档 ----------
var closed = false;
try
{
    await Call("create_document", expect: "Created");
    var created = await Call("list_documents", expect: "\"current\":true");

    // ---------- 写入和读回 ----------
    const string Markdown = """
        报告标题 {style="Title" align=center}
        # 绪论 {#intro}
        这是**粗体**、*斜体*、~~删除线~~、`code`、<u>下划线</u>、H<sub>2</sub>O 与 E=mc<sup>2</sup>，以及[红色]{color=#C00000 size=14}。{firstline=2ch}
        ## 背景
        - 第一项
        - 第二项
          - 嵌套项
        1. 步骤一
        2. 步骤二
        > 引用：知识就是力量。
        行内公式 $\alpha+\beta=\gamma$，脚注^[这是脚注。]，链接 [示例](https://example.com)，见[绪论](#intro)。
        $$\frac{a}{b}+\sqrt{x^2+1}$$
        ```python
        print("hi")
        ```
        | 地区 | Q1 | Q2 |
        |:---|---:|---:|
        | 华东 | 120 | 135 |
        | 合计 | < | 255 |
        # 方法
        正文 TODO 一处，TODO 两处。
        """;
    await Call("insert_content", new() { ["markdown"] = Markdown }, expect: "Inserted p1");
    var read = await Call("read_document", expect: ["# 绪论 {#intro}", "> 引用", "**粗体**", "$$", "^[这是脚注。]", "[示例](https://example.com)", "```", "| 华东 | 120 | 135 |", "<"]);
    await Call("get_outline", expect: ["Headings:", "绪论", "table 1"]);
    await Call("find_text", new() { ["query"] = "TODO" }, expect: "\"count\":2");
    await Call("find_text", new() { ["query"] = "T[A-Z]+O", ["mode"] = "regex" }, expect: "\"count\":2");
    await Call("get_document_info", expect: "\"paragraphs\"");

    // ---------- 格式和样式 ----------
    await Call("format_text", new() { ["location"] = "text:\"TODO\"#all", ["bold"] = true, ["highlight"] = "yellow" }, expect: "Formatted 2 ranges");
    await Call("format_paragraph", new() { ["location"] = "heading:方法", ["spaceBefore"] = "12pt", ["keepWithNext"] = true }, expect: "Formatted");
    await Call("set_style", new() { ["name"] = "Heading 1", ["color"] = "#1F3864", ["size"] = 18 }, expect: ["Updated style", "18pt"]);
    await Call("set_style", new() { ["name"] = "要点段落", ["basedOn"] = "Normal", ["bold"] = true, ["color"] = "accent2" }, expect: ["Created style '要点段落'", "based on"]);
    await Call("format_paragraph", new() { ["location"] = "p:3", ["style"] = "要点段落" }, expect: "Formatted");
    await Call("list_styles", expect: ["Heading 1", "要点段落", "color accent2"]);
    await Call("set_style", new() { ["name"] = "Strong", ["bold"] = false, ["type"] = "paragraph" }, expectError: true, expect: "existing character style");
    await Call("set_heading_numbering", new() { ["scheme"] = "1.1.1" }, expect: "numbered");
    await Call("read_document", new() { ["to"] = 4 }, expect: "num=1");
    await Call("set_list", new() { ["location"] = "text:\"步骤一\"", ["kind"] = "number", ["format"] = "(a)" }, expect: "numbered list");
    await Call("replace_text", new() { ["find"] = "TODO", ["replace"] = "待办" }, expect: "Replaced 2");

    // ---------- 表格 ----------
    await Call("add_table", new()
    {
        ["rows"] = J(new[] { new[] { "指标", "2023", "2024" }, new[] { "收入", "21.3", "25.8" }, new[] { "利润", "3.4", "4.6" } }),
        ["at"] = "heading:方法", ["caption"] = "主要指标", ["captionLabel"] = "表", ["style"] = "Grid Table 4 Accent 1",
    }, expect: "Added table 2");
    await Call("update_table", new()
    {
        ["table"] = 2, ["addRows"] = "1", ["setCells"] = J(new[] { new { row = 4, column = 1, text = "**合计**" }, new { row = 4, column = 3, text = "30.4" } }),
        ["cells"] = "col:3", ["textAlign"] = "right", ["merge"] = "4,1:4,2",
    }, expect: ["added 1 row", "merged"]);
    await Call("read_document", new() { ["location"] = "table:2" }, expect: "**合计**");

    // ---------- 图表 ----------
    var series = J(new[] { new { name = "华东", values = new double[] { 120, 135, 150 } }, new { name = "华南", values = new double[] { 98, 112, 125 } } });
    await Call("add_chart", new()
    {
        ["type"] = "column", ["categories"] = new[] { "Q1", "Q2", "Q3" }, ["series"] = series, ["title"] = "销售额", ["at"] = "end",
        ["caption"] = "季度销售额", ["captionLabel"] = "图", ["dataLabels"] = true,
    }, expect: "Added chart 1 (column, 2 series × 3 points");
    await Call("get_chart", new() { ["chart"] = 1 }, expect: ["\"title\":\"销售额\"", "[120,135,150]"]);
    await Call("update_chart", new() { ["chart"] = 1, ["series"] = J(new[] { new { name = "华东", values = new double[] { 1, 2, 3 } } }), ["legend"] = "top" }, expect: "data");
    await Call("get_chart", new() { ["chart"] = 1 }, expect: ["[1,2,3]", "\"legend\":\"top\""]);
    await Call("add_chart", new()
    {
        ["type"] = "waterfall", ["categories"] = new[] { "期初", "收入", "成本", "期末" }, ["series"] = J(new[] { new { name = "金额", values = new double[] { 100, 50, -30, 120 } } }),
        ["totals"] = new[] { "期初", "期末" }, ["title"] = "利润桥", ["at"] = "end",
    }, expect: "Added chart 2 (waterfall");
    await Call("update_chart", new() { ["chart"] = 2, ["title"] = "利润桥（万元）" }, expect: "options");
    await Call("get_chart", new() { ["chart"] = 2 }, expect: ["\"type\":\"waterfall\"", "利润桥（万元）", "\"totals\":[\"期初\",\"期末\"]"]);
    await Call("add_chart", new() { ["type"] = "bogus", ["series"] = series }, expectError: true, expect: "Unknown chartType");

    // ---------- SmartArt、形状、图片 ----------
    await Call("add_smartart", new() { ["layout"] = "process1", ["text"] = "计划\n执行\n检查\n处理", ["height"] = 100 }, expect: "Added SmartArt");
    var page = await Call("render_pages", new() { ["pages"] = "1", ["scale"] = 0.5 }, expect: "rendered");
    var picture = Path.Combine(outDir, $"{images:00}-render_pages.png");
    await Call("insert_content", new() { ["markdown"] = $"![第一页截图]({picture.Replace('\\', '/')}){{width=120}}", ["at"] = "end" }, expect: "Inserted");
    await Call("update_object", new() { ["target"] = "image:1", ["wrap"] = "square", ["align"] = "right", ["width"] = "3cm" }, expect: ["wrap square", "floating"]);
    await Call("add_shape", new() { ["type"] = "roundedRectangle", ["text"] = "要点框", ["at"] = "heading:方法", ["fill"] = "#DEEBF7", ["name"] = "要点框" }, expect: "Added");
    await Call("update_object", new() { ["target"] = "shape:要点框", ["width"] = 160 }, expect: "size");

    // ---------- 版式 ----------
    await Call("page_setup", new() { ["paper"] = "A4", ["margins"] = "2.5cm" }, expect: "A4 portrait");
    await Call("set_header_footer", new() { ["kind"] = "header", ["text"] = "冒烟测试\t\t内部资料", ["line"] = true }, expect: "冒烟测试");
    await Call("set_header_footer", new() { ["kind"] = "footer", ["text"] = "第 [[page]] 页 / 共 [[pages]] 页 {align=center}" }, expect: "第 1 页");
    await Call("set_watermark", new() { ["text"] = "草稿" }, expect: "Added watermark");
    await Call("set_watermark", new() { ["remove"] = true }, expect: "Removed");

    // ---------- 引用 ----------
    await Call("add_caption", new() { ["target"] = "table:1", ["text"] = "区域数据", ["label"] = "表" }, expect: "Added caption");
    await Call("insert_cross_reference", new() { ["at"] = "text:\"正文\"", ["to"] = "表 1" }, expect: "表 1");
    await Call("manage_bookmarks", new() { ["action"] = "add", ["name"] = "method", ["location"] = "heading:方法" }, expect: "Added bookmark");
    await Call("manage_bookmarks", expect: ["\"name\":\"method\"", "\"name\":\"intro\""]);
    await Call("update_fields", expect: "Updated");

    // ---------- 审阅 ----------
    await Call("add_comment", new() { ["location"] = "text:\"知识就是力量\"", ["text"] = "出处？", ["author"] = "Smoke" }, expect: "Added comment 1");
    await Call("update_comment", new() { ["comment"] = "1", ["reply"] = "培根", ["resolved"] = true }, expect: ["replied", "resolved"]);
    await Call("list_comments", expect: ["\"author\":\"Smoke\"", "培根"]);
    await Call("track_changes", new() { ["enabled"] = true }, expect: "on");
    await Call("replace_text", new() { ["find"] = "步骤二", ["replace"] = "步骤 2" }, expect: ["Replaced 1", "Track changes is on: recorded as"]);
    await Call("track_changes", new() { ["enabled"] = false }, expect: "off");
    await Call("list_revisions", expect: ["\"type\":\"insert\"", "\"type\":\"delete\""]);
    await Call("review_revisions", new() { ["action"] = "accept" }, expect: "0 left");
    await Call("update_comment", new() { ["comment"] = "all", ["delete"] = true }, expect: "Deleted all");

    // ---------- 边框、空段落、相邻表格（pi 画表时暴露的问题） ----------
    await Call("insert_content", new() { ["markdown"] = "[[pagebreak]]\n表 2-3-1 记录表 {align=center borders=bottom:2.25}", ["at"] = "end" }, expect: "Inserted");
    await Call("add_table", new()
    {
        ["rows"] = J(new[] { new[] { "项目", "数值" }, new[] { "阈值", "1.2" } }), ["at"] = "end", ["header"] = 1, ["borders"] = "threeLine",
    }, expect: "Added table 3");
    await Call("insert_content", new() { ["markdown"] = "", ["at"] = "end" }, expect: "Inserted");
    await Call("add_table", new() { ["rows"] = J(new[] { new[] { "探测器类型：", "放射源：" } }), ["at"] = "end", ["borders"] = "none" }, expect: "Added table 4");
    await Call("add_table", new() { ["rows"] = J(new[] { new[] { "高压/V", "", "" }, new[] { "计数", "", "" } }), ["at"] = "end" }, expect: "Added table 5");
    await Call("update_table", new() { ["table"] = 5, ["borders"] = "all:0.5, top: 2.25pt, bottom:2.25, left:none, right:none" }, expect: "formatted");
    await Call("update_table", new() { ["table"] = 5, ["cells"] = "2,2:2,3", ["borders"] = "outside:1.5:#C00000" }, expect: "formatted 2 cell(s)");
    await Call("update_table", new() { ["table"] = 5, ["borders"] = "sideways:1" }, expectError: true, expect: "Unknown border side");
    var bordered = await Call("get_outline", expect: "table 5");
    await Call("read_document", new() { ["location"] = "table:3" }, expect: ["borders top:1.5", "header:0.75"]);
    await Call("read_document", new() { ["location"] = "table:4" }, expect: "insideV:none");
    await Call("read_document", new() { ["location"] = "table:5" }, expect: ["top:2.25", "left:none"]);
    await Call("insert_content", new() { ["markdown"] = "| E | F |\n|---|---|\n| 5 | 6 |\n\n| G | H |\n|---|---|\n| 7 | 8 |", ["at"] = "end" }, expect: "Inserted");
    await Call("get_outline", expect: ["table 6", "table 7"]);

    // ---------- 公式编号、制表位、整段字体、继承缩进、图表间距、出错回滚 ----------
    await Call("insert_content", new()
    {
        ["markdown"] = @"$$E=mc^2$$ (1)
$$a^2+b^2=c^2 \tag{2}$$
第一章 绪论	1 {tabs=right:end:dots firstline=0}", ["at"] = "end",
    }, expect: "Inserted");
    await Call("read_document", new() { ["location"] = "text:\"第一章 绪论\"" }, expect: "tabs=right:");
    await Call("read_document", new() { ["from"] = 1 }, expect: ["$$E=mc^2$$ (1)", "$$a^2+b^2=c^2$$ (2)"]);
    await Call("insert_content", new() { ["markdown"] = "A．3\tB．4\tC．5\tD．6", ["at"] = "end" }, expect: "Inserted");
    await Call("format_paragraph", new()
    {
        ["location"] = "text:\"A．3\"", ["tabStops"] = "left:4cm,left:8cm,left:12cm", ["font"] = "黑体", ["size"] = 13, ["bold"] = true,
    }, expect: "Formatted");
    await Call("read_document", new() { ["location"] = "text:\"A．3\"" }, expect: ["tabs=left:113.4pt", "font=\"黑体\""]);
    var installedFont = await Call("format_paragraph", new() { ["location"] = "text:\"A．3\"", ["font"] = "SimHei", ["eastAsiaFont"] = "宋体" }, expect: "Formatted");
    Check(!installedFont.Contains("not installed"), "no font note for installed fonts (SimHei, 宋体)");
    await Call("format_text", new() { ["location"] = "text:\"A．3\"", ["eastAsiaFont"] = "不存在的字体XYZ" }, expect: "font '不存在的字体XYZ' is not installed");
    await Call("insert_content", new() { ["markdown"] = "[注]{eafont=\"缺失字体ABC\" font=Arial}", ["at"] = "end" }, expect: ["Inserted", "'缺失字体ABC' is not installed"]);
    await Call("set_style", new() { ["name"] = "Normal", ["firstLineIndent"] = "2ch" }, expect: "first line 2ch");
    await Call("set_style", new() { ["name"] = "Heading 1", ["firstLineIndent"] = 0, ["leftIndent"] = 0 }, expect: "first line 0");
    await Call("com_invoke", new() { ["path"] = "Styles(-2).ParagraphFormat.CharacterUnitFirstLineIndent" }, expect: "0.01");
    await Call("set_style", new() { ["name"] = "Normal", ["firstLineIndent"] = 0 }, expect: "Updated");
    await Call("add_chart", new()
    {
        ["type"] = "column", ["categories"] = new[] { "A", "B" }, ["series"] = J(new[] { new { name = "s", values = new double[] { 1, 2 } } }),
        ["gapWidth"] = 80, ["gridlines"] = false, ["at"] = "end",
    }, expect: "Added chart");
    var before = await Call("get_outline");
    await Call("add_chart", new()
    {
        ["type"] = "pie", ["categories"] = new[] { "A", "B" }, ["series"] = J(new[] { new { name = "s", values = new double[] { 1, 2 } } }),
        ["gapWidth"] = 80, ["at"] = "end",
    }, expectError: true, expect: "undone");
    Check(await Call("get_outline") == before, "a failed add_chart leaves the document unchanged");

    // ---------- 撤销、错误处理 ----------
    await Call("insert_content", new() { ["markdown"] = "临时段落", ["at"] = "end" }, expect: "Inserted");
    await Call("undo", expect: "Undid 1");
    await Call("read_document", new() { ["location"] = "text:\"临时段落\"" }, expectError: true);
    await Call("format_text", new() { ["location"] = "p:9999", ["bold"] = true }, expectError: true);
    await Call("com_invoke", new() { ["path"] = "Paragraphs.Count" }, expect: "result");
    await Call("com_invoke", new() { ["path"] = "Application.Quit" }, expectError: true);

    // ---------- 渲染、导出、关闭 ----------
    await Call("render_pages", new() { ["pages"] = "all", ["scale"] = 0.6 }, expect: "rendered");
    var docx = Path.Combine(outDir, "smoke.docx");
    var pdf = Path.Combine(outDir, "smoke.pdf");
    var md = Path.Combine(outDir, "smoke.md");
    foreach (var file in new[] { docx, pdf, md })
    {
        File.Delete(file);
    }

    await Call("save_document", new() { ["path"] = pdf }, expect: "Exported");
    await Call("save_document", new() { ["path"] = md }, expect: "as markdown");
    await Call("save_document", new() { ["path"] = docx }, expect: "Saved");
    Check(File.Exists(docx) && File.Exists(pdf) && File.Exists(md), "docx, pdf and md were written");
    Check(File.Exists(md) && File.ReadAllText(md).Contains("# 1 绪论", StringComparison.Ordinal) == false && File.ReadAllText(md).Contains("绪论", StringComparison.Ordinal), "markdown export has the content");
    await Call("close_document", new() { ["discard"] = true }, expect: "Closed");
    closed = true;

    // ---------- 表格前插入、出错回滚、参数名检查、斜线表头、空行（新文档） ----------
    await Call("create_document", expect: "Created");
    closed = false;
    await Call("add_table", new()
    {
        ["rows"] = J(new[] { new[] { "星期\n节次", "<", "一", "二" }, new[] { "上午", "1", "语文", "数学" }, new[] { "^", "2", "数学", "英语" }, new[] { "午休", "<", "<", "<" } }),
    }, expect: "Added table 1");
    await Call("insert_content", new() { ["markdown"] = "# 课程表", ["at"] = "start", ["position"] = "before" }, expect: "Inserted p1");
    await Call("insert_content", new() { ["markdown"] = "说明段", ["at"] = "table:1", ["position"] = "before" }, expect: "Inserted p2");
    await Call("update_table", new() { ["table"] = 1, ["borders"] = "foo:1" }, expectError: true, expect: "undone");
    // 意思明确的别名照办并提示；拼写相近的不猜，报错给出建议
    await Call("update_table", new() { ["table"] = 1, ["cells"] = "row:1", ["fill"] = "#DDEBF7" }, expect: ["formatted", "Read 'fill' as 'shading'"]);
    await Call("update_table", new() { ["table"] = 1, ["cells"] = "row:1", ["shadng"] = "#DDEBF7" }, expectError: true, expect: "did you mean 'shading'");
    await Call("update_table", new() { ["table"] = 1, ["cells"] = "row:1", ["shading"] = "#DDEBF7", ["diagonalHeader"] = "星期/节次" }, expect: "diagonal header in cell (1,1)");
    await Call("add_table", new() { ["rows"] = J(new[] { new[] { "x", "y" } }), ["at"] = "table:1", ["position"] = "before" }, expect: "Added table 1");
    await Call("insert_content", new() { ["markdown"] = "甲\n\n\n乙", ["at"] = "end" }, expect: "Inserted");
    // 只有 {…} 的一行是带属性的空段落（read_document 也这样写空段落），不是正文
    await Call("insert_content", new() { ["markdown"] = "{line=40pt}", ["at"] = "end" }, expect: "Inserted");
    await Call("com_invoke", new() { ["path"] = "Paragraphs.Last.LineSpacing" }, expect: "\"result\":40");
    await Call("com_invoke", new() { ["path"] = "Paragraphs.Last.Range.Text" }, expect: "\"result\":\"\\r\"");
    // 读的范围超出末尾不报错；render_pages 说每页是哪几段
    await Call("read_document", new() { ["location"] = "p:1-999" }, expect: "showing p1–");
    await Call("render_pages", new() { ["pages"] = "1", ["scale"] = 0.5 }, expect: "Page 1: p1–");
    await Call("com_invoke", new() { ["path"] = "Range(Paragraphs(1).Range.Start, 1)" }, expectError: true, expect: "quote its path after '='");
    await Call("insert_content", new() { ["markdown"] = "自______年____月____日起，___年__月 **粗**", ["at"] = "end" }, expect: "Inserted");
    await Call("com_invoke", new() { ["path"] = "Paragraphs.Last.Range.Text" }, expect: "自______年____月____日起，___年__月 粗");
    await Call("com_invoke", new() { ["path"] = "Paragraphs.Last.Range.Characters(2).Bold" }, expect: "\"result\":0");
    await Call("read_document", expect:
    [
        "[p1] # 课程表", "[p2] 说明段", "| x | y |", "| 星期<br>节次 | < | 一 | 二 |", "| ^ | 2 | 数学 | 英语 |", "] 甲\n[p", "]\n[p", "] 乙",
    ]);
    await Call("get_outline", expect: ["table 1:", "table 2:"]);
    await Call("com_invoke", new() { ["path"] = "Tables(2).Cell(1,1).Borders(-7).LineStyle" }, expect: "\"result\":1");
    // 有横向、竖向合并的表格：列宽和 col: 选择都按网格列算
    await Call("update_table", new() { ["table"] = 2, ["columnWidths"] = new[] { "40", "40", "100", "100" } }, expect: "column widths");
    await Call("com_invoke", new() { ["path"] = "Tables(2).Cell(1,1).Width" }, expect: "\"result\":80");
    await Call("com_invoke", new() { ["path"] = "Tables(2).Cell(1,2).Width" }, expect: "\"result\":100");
    await Call("update_table", new() { ["table"] = 2, ["cells"] = "col:3", ["shading"] = "#FFFF00" }, expect: "formatted 3 cell(s)");
    await Call("com_invoke", new() { ["path"] = "Tables(2).Cell(1,2).Shading.BackgroundPatternColor" }, expect: "\"result\":65535");
    await Call("update_table", new() { ["table"] = 2, ["columnWidths"] = new[] { "200", "200", "200", "200" } }, expect: "wider than the");
    await Call("update_table", new() { ["table"] = 2, ["columnWidths"] = new[] { "40", "40" } }, expectError: true, expect: "has 4 columns");
    await Call("set_style", new() { ["name"] = "Normal", ["lineSpacing"] = 1.5 }, expect: ["Updated style 'Normal", "Styles based on it change too"]);
    // 几处不相邻的段落编成同一个列表；只收一个位置的参数给了几处时报错而不是只做第一处
    await Call("insert_content", new() { ["markdown"] = "条款甲\n细项\n条款乙\n条款丙", ["at"] = "end" }, expect: "Inserted");
    var clauses = await Call("read_document", new() { ["location"] = "text:\"条款甲\"" });
    var firstClause = int.Parse(System.Text.RegularExpressions.Regex.Match(clauses, @"\[p(\d+)").Groups[1].Value);
    await Call("set_list", new() { ["location"] = $"p:{firstClause},{firstClause + 2},{firstClause + 3}", ["kind"] = "number", ["format"] = "第一条" },
        expect: "numbers: 第一条, 第二条, 第三条");
    await Call("insert_content", new() { ["markdown"] = "x", ["at"] = $"p:{firstClause},{firstClause + 2}" }, expectError: true, expect: "takes one location");
    // 一题一题编号、接着前面同格式的列表编；\v 是段内换行；题后留白的段后距要能生效或给提示
    var quiz = await Call("insert_content", new() { ["markdown"] = "选甲（　）\vA. 1\tB. 2\n选乙 {after=40}\n选丙", ["at"] = "end" }, expect: "Inserted");
    var q = int.Parse(System.Text.RegularExpressions.Regex.Match(quiz, @"Inserted p(\d+)").Groups[1].Value);
    await Call("com_invoke", new() { ["path"] = $"Paragraphs({q}).Range.Text" }, expect: "\\u000BA. 1\\tB. 2");
    await Call("set_list", new() { ["location"] = $"p:{q}", ["kind"] = "number", ["format"] = "(1)" }, expect: "numbers: (1)");
    await Call("set_list", new() { ["location"] = $"p:{q + 1}", ["kind"] = "number", ["format"] = "(1)", ["continuePrevious"] = true },
        expect: ["numbers: (2)", "adds no space between paragraphs of the same style"]);
    await Call("com_invoke", new() { ["path"] = $"Paragraphs({q + 2}).Range.ListFormat.ApplyListTemplateWithLevel(\"=Paragraphs({q}).Range.ListFormat.ListTemplate\", True)" });
    await Call("com_invoke", new() { ["path"] = $"Paragraphs({q + 2}).Range.ListFormat.ListString" }, expect: "(3)");
    await Call("insert_content", new() { ["markdown"] = "1. 题一 {after=40}\n2. 题二", ["at"] = "end" }, expect: "Inserted");
    // 两个列表项的纵向位置差 = 一行 + 40pt 段后距（列出段落样式本来会吞掉这 40pt）
    double Top(string json) => double.Parse(System.Text.RegularExpressions.Regex.Match(json, "\"result\":([0-9.]+)").Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
    var gap = Top(await Call("com_invoke", new() { ["path"] = "Paragraphs.Last.Range.Information(6)" })) -
              Top(await Call("com_invoke", new() { ["path"] = "Paragraphs.Last.Previous.Range.Information(6)" }));
    Check(gap > 45, $"list item after=40 shows (gap {gap}pt)");
    // 图表系列用主题色 accent1：图表按 Office 编号，Accent1=5（按 Word 的编号 4 会变成浅灰）
    await Call("add_chart", new() { ["type"] = "column", ["categories"] = J(new[] { "A", "B" }), ["at"] = "end",
        ["series"] = J(new[] { new { name = "s", values = new[] { 1, 2 }, color = "accent1" } }) }, expect: "Added");
    var shapes = (int)Top(await Call("com_invoke", new() { ["path"] = "InlineShapes.Count" }));
    await Call("com_invoke", new() { ["path"] = $"InlineShapes({shapes}).Chart.SeriesCollection(1).Format.Fill.ForeColor.RGB" }, expect: "\"result\":12874308");
    await Call("page_setup", new() { ["columnSpacing"] = "1cm" }, expect: "columnSpacing was skipped");
    // 逐节改方向的中途 Word 会把连续分节符改成"下一页"，改完要恢复（否则标题和正文被拆成两页）
    await Call("insert_content", new() { ["markdown"] = "[[section continuous]]\n分节后", ["at"] = "end" }, expect: "Inserted");
    await Call("page_setup", new() { ["section"] = "all", ["orientation"] = "landscape" }, expect: "landscape");
    await Call("com_invoke", new() { ["path"] = "Sections.Last.PageSetup.SectionStart" }, expect: "\"result\":0");
    await Call("page_setup", new() { ["section"] = "all", ["orientation"] = "portrait" }, expect: "portrait");
    // 先设标题编号再插标题：插进来的标题不能平白缩进
    await Call("set_heading_numbering", new() { ["scheme"] = "1.1.1", ["levels"] = 2 }, expect: "numbered");
    await Call("insert_content", new() { ["markdown"] = "# 总结\n## 后续计划", ["at"] = "end" }, expect: "Inserted");
    await Call("com_invoke", new() { ["path"] = "Paragraphs.Last.LeftIndent" }, expect: "\"result\":0");
    // 带编号的标题改颜色：编号（跟段落标记走）也要变；com_invoke 一次查几个值
    await Call("format_paragraph", new() { ["location"] = "heading:总结", ["color"] = "#C00000" }, expect: "Formatted");
    await Call("com_invoke", new() { ["path"] = "[Paragraphs.Last.Previous.Range.Characters.Last.Font.Color, Paragraphs.Last.Previous.Range.Characters.First.Font.Color, Nope]" },
        expect: ["\"result\":192", "\"error\":"]);
    await Call("get_guide", expect: ["Markdown notation", "Locations"]);
    // 纸张和方向一起给时方向要生效；com_invoke 数值属性收到数字字符串按数值设
    await Call("page_setup", new() { ["paper"] = "A4", ["orientation"] = "landscape", ["margins"] = "2cm" }, expect: "A4 landscape");
    await Call("com_invoke", new() { ["path"] = "Sections(1).PageSetup.LeftMargin", ["action"] = "set", ["value"] = "60" }, expect: "\"result\":60");
    await Call("page_setup", new() { ["orientation"] = "portrait" }, expect: "A4 portrait");
    // 末行有合并格时加行：新行是完整的列
    await Call("add_table", new() { ["rows"] = J(new[] { new[] { "指标", "2023", "2024" }, new[] { "合计", "<", "30" } }) }, expect: "Added table");
    var merged = await Call("get_outline");
    var lastTable = System.Text.RegularExpressions.Regex.Matches(merged, @"table (\d+):").Count;
    await Call("update_table", new() { ["table"] = lastTable, ["addRows"] = "1", ["setCells"] = J(new[] { new { row = 3, column = 3, text = "x" } }) }, expect: "added 1 row");
    await Call("add_table", new() { ["rows"] = J(new[] { new[] { "a", "b" } }), ["style"] = "Grid Table 4 - Accent 1" }, expect: "Added table");
    await Call("close_document", new() { ["discard"] = true }, expect: "Closed");
    closed = true;
    Check(Process.GetProcessesByName("EXCEL").Length <= excelBefore, "no Excel process was left behind");
}
finally
{
    // 中途出错（服务崩溃、调用抛异常）也要把测试文档关掉，不留窗口给用户
    if (!closed)
    {
        try
        {
            await client.CallToolAsync("close_document", new Dictionary<string, object?> { ["discard"] = true });
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            Console.Error.WriteLine($"Could not close the test document: {e.Message}");
        }
    }
}

Console.WriteLine(failures == 0 ? "All passed." : $"{failures} failure(s).");
return failures == 0 ? 0 : 1;

static string Truncate(string text, int max) => text.Length <= max ? text : text[..max] + "…";

static string FindRepoRoot()
{
    for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir != null; dir = dir.Parent)
    {
        if (File.Exists(Path.Combine(dir.FullName, "src", "WordMcp", "WordMcp.csproj")))
        {
            return dir.FullName;
        }
    }

    throw new InvalidOperationException("src/WordMcp/WordMcp.csproj not found above " + AppContext.BaseDirectory);
}
