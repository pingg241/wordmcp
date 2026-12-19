using System.Diagnostics;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

// 生成 src/WordMcp/Resources/chart-templates.zip：每种图表一份 Word 原生的图表 XML、样式和配色部件。
// wordmcp 创建图表时以它们为模板，只换数据，外观和在 Word 里插入的完全一样（Word 图表的字号比 PowerPoint 的小一档）。
// 普通图表：另起一个不可见的 Word（new Application 总是新进程，不碰用户已开的 Word），用 AddChart2 建出来，另存副本后从包里取出部件。
// AddChart2 会启动 Excel 承载图表数据：运行前已有 Excel 时不执行，结束后关掉本工具引出的 Excel。
// 新式图表（瀑布图、树状图等）Word 的对象模型建不出来（"命令失败"），取 pptmcp 从 PowerPoint 采集的模板，
// 把 PowerPoint 的字号换成 Word 的（两者的样式部件只有字号不同：11.97→9、13.3→10、18.62→14 磅）。
// 用法：dotnet run --project tools/ChartTemplates [pptmcp 的 chart-templates.zip]

var root = FindRepoRoot();
var output = Path.Combine(root, "src", "WordMcp", "Resources", "chart-templates.zip");
var artifacts = Path.Combine(root, "artifacts");
Directory.CreateDirectory(artifacts);
string CopyPath(string name) => Path.Combine(artifacts, $"chart-template-{name}.docx");

// 名称与 XlChartType 值
(string Name, int Type)[] charts =
[
    ("column", 51), ("stackedColumn", 52), ("stackedColumn100", 53),
    ("bar", 57), ("stackedBar", 58), ("stackedBar100", 59),
    ("line", 4), ("lineMarkers", 65), ("stackedLine", 63),
    ("pie", 5), ("doughnut", -4120),
    ("area", 1), ("stackedArea", 76),
    ("scatter", -4169), ("scatterLines", 74), ("scatterSmooth", 72),
    ("radar", -4151), ("radarFilled", 82), ("bubble", 15),
];
string[] modern = ["treemap", "histogram", "waterfall", "sunburst", "boxWhisker", "pareto", "funnel"];
var pptTemplates = args.Length > 0 ? args[0] : Path.Combine(root, "..", "pptmcp", "src", "PptMcp", "Resources", "chart-templates.zip");

var watch = Stopwatch.StartNew();
void Log(string message) => Console.WriteLine($"[{watch.Elapsed:mm\\:ss\\.f}] {message}");

// 副本留在 artifacts/ 里直到打包完成，中途失败重跑时只补缺的
var missing = charts.Where(c => !File.Exists(CopyPath(c.Name))).ToList();
if (missing.Count > 0)
{
    if (Process.GetProcessesByName("EXCEL").Length > 0)
    {
        Console.Error.WriteLine("Excel is running. Close it first; Word's AddChart2 starts Excel and this tool quits the Excel it caused.");
        return 1;
    }

    Capture(missing);
}

File.Delete(output);
using (var target = ZipFile.Open(output, ZipArchiveMode.Create))
{
    foreach (var (name, _) in charts)
    {
        using var source = ZipFile.OpenRead(CopyPath(name));
        XDocument Load(string part)
        {
            using var stream = source.GetEntry(part)!.Open();
            return XDocument.Load(stream);
        }

        void Copy(string from, string to)
        {
            using var input = source.GetEntry(from)!.Open();
            using var stream = target.CreateEntry(to).Open();
            input.CopyTo(stream);
        }

        XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        (string Type, string Target)[] Relations(string part)
        {
            var path = Path.GetDirectoryName(part)!.Replace('\\', '/') + "/_rels/" + Path.GetFileName(part) + ".rels";
            return Load(path).Root!.Elements(rel + "Relationship")
                .Select(e => ((string)e.Attribute("Type")!, Resolve(part, (string)e.Attribute("Target")!))).ToArray();
        }

        var chart = Relations("word/document.xml").Single(r => r.Type.EndsWith("/chart") || r.Type.EndsWith("/chartEx")).Target;
        Copy(chart, $"{name}/{(chart.Contains("chartEx") ? "chartEx" : "chart")}.xml");
        foreach (var (type, part) in Relations(chart))
        {
            if (type.EndsWith("/chartStyle"))
            {
                Copy(part, $"{name}/style.xml");
            }
            else if (type.EndsWith("/chartColorStyle"))
            {
                Copy(part, $"{name}/colors.xml");
            }
        }
    }

    if (File.Exists(pptTemplates))
    {
        using var source = ZipFile.OpenRead(pptTemplates);
        foreach (var name in modern)
        {
            foreach (var entry in source.Entries.Where(e => e.FullName.StartsWith(name + "/", StringComparison.Ordinal)))
            {
                using var reader = new StreamReader(entry.Open());
                var xml = Regex.Replace(reader.ReadToEnd(), @"\bsz=""(\d+)""", m => m.Groups[1].Value switch
                {
                    "1197" => "sz=\"900\"",
                    "1330" => "sz=\"1000\"",
                    "1862" => "sz=\"1400\"",
                    "1596" => "sz=\"1200\"",
                    _ => m.Value,
                });
                using var writer = new StreamWriter(target.CreateEntry(entry.FullName).Open());
                writer.Write(xml);
            }

            Log($"{name} (from PowerPoint)");
        }
    }
    else
    {
        Console.Error.WriteLine($"{pptTemplates} not found: modern charts ({string.Join(", ", modern)}) are left out.");
    }
}

foreach (var (name, _) in charts)
{
    File.Delete(CopyPath(name));
}

Log($"wrote {output}");
return 0;

// 每种图表各起一个 Word：同一个 Word 里建过两个图表后，第三个总是撞上"图表数据网格已打开"，关工作簿、退 Excel 都不管用
void Capture(List<(string Name, int Type)> missing)
{
    foreach (var (name, type) in missing)
    {
        var before = Process.GetProcessesByName("WINWORD").Select(p => p.Id).ToHashSet();
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application")!)!;
        var started = Process.GetProcessesByName("WINWORD").Where(p => !before.Contains(p.Id)).ToList();
        try
        {
            // 新式图表在不可见的 Word 里建不出来（"命令失败"）
            app.Visible = type >= 117;
            app.DisplayAlerts = 0;
            dynamic document = app.Documents.Add();
            try
            {
                // 新式图表（树状图等）只能用浮动的 Shapes.AddChart2 建，InlineShapes 上报"命令失败"
                if (type >= 117)
                {
                    document.Shapes.AddChart2(-1, type, 60f, 40f, 432f, 252f, document.Range(0, 0));
                }
                else
                {
                    document.InlineShapes.AddChart2(-1, type, document.Range(0, 0));
                }
                document.SaveAs2(CopyPath(name), 16, AddToRecentFiles: false);
            }
            finally
            {
                document.Close(0);
            }
        }
        finally
        {
            app.Quit(0);
            foreach (var process in started)
            {
                if (!process.WaitForExit(10_000))
                {
                    process.Kill();
                }
            }

            QuitExcel();
        }

        Log($"{name} ({type})");
    }
}

// 运行前没有 Excel（见上面的检查）：本工具运行期间启动、没有窗口的 Excel 是 AddChart2 引出来的，等它自己退出，不退就结束掉
static void QuitExcel()
{
    var toolStart = Process.GetCurrentProcess().StartTime;
    foreach (var excel in Process.GetProcessesByName("EXCEL"))
    {
        if (excel.StartTime >= toolStart && excel.MainWindowHandle == 0 && !excel.WaitForExit(10_000))
        {
            excel.Kill();
        }
    }
}

// 关系里的相对路径 → 包内绝对路径
static string Resolve(string part, string target)
{
    var parts = (Path.GetDirectoryName(part)!.Replace('\\', '/') + "/" + target).Split('/').ToList();
    for (var i = 0; i < parts.Count; i++)
    {
        if (parts[i] == "..")
        {
            parts.RemoveRange(i - 1, 2);
            i -= 2;
        }
    }

    return string.Join("/", parts);
}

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
