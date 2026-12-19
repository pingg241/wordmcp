using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace WordMcp.Com;

/// <summary>
/// 找到本机正在运行的 Word。Word 和 PowerPoint 不同：new Application() 总是另起一个进程，所以必须先从运行对象表（ROT）接上已有的实例。
/// ROT 里只登记一个 Word.Application（最早注册的那个），用户同时开着几个 Word 时，其余实例只能经由它们登记的已保存文档找到。
/// 只在 STA 线程上使用。
/// </summary>
internal static class WordInstances
{
    private const string ProgId = "Word.Application";

    // 用户双击打开的文件也会登记文件名字；只认 Word 能打开的扩展名，其余（xlsx、pptx……）跳过，免得把别的程序拉起来
    private static readonly HashSet<string> WordExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".docx", ".docm", ".doc", ".dotx", ".dotm", ".dot", ".rtf", ".odt", ".txt", ".xml", ".htm", ".html", ".mht", ".mhtml",
    };

    public static bool IsRunning() => Process.GetProcessesByName("WINWORD").Length > 0;

    /// <summary>可以接上的全部 Word 实例，有可见窗口、开着文档的排在前面。</summary>
    public static List<Word.Application> Find()
    {
        var found = new List<Word.Application>();
        if (!IsRunning())
        {
            return found;
        }

        void Add(Word.Application? app)
        {
            // 同一个 COM 对象在同一套间里只有一个 RCW，按引用去重即可
            if (app != null && !found.Any(a => ReferenceEquals(a, app)))
            {
                found.Add(app);
            }
        }

        Add(Active());
        foreach (var document in RegisteredDocuments())
        {
            Add(Try(() => document.Application));
        }

        return found
            .OrderByDescending(a => Try(() => a.Visible))
            .ThenByDescending(a => Try(() => a.Documents.Count))
            .ToList();
    }

    private static Word.Application? Active()
    {
        if (CLSIDFromProgID(ProgId, out var clsid) != 0)
        {
            return null;
        }

        return GetActiveObject(ref clsid, 0, out var unknown) == 0 ? unknown as Word.Application : null;
    }

    private static IEnumerable<Word.Document> RegisteredDocuments()
    {
        if (GetRunningObjectTable(0, out var rot) != 0)
        {
            yield break;
        }

        rot.EnumRunning(out var monikers);
        var batch = new IMoniker[1];
        CreateBindCtx(0, out var context);
        while (monikers.Next(1, batch, 0) == 0)
        {
            string? name = null;
            try
            {
                batch[0].GetDisplayName(context, null, out name);
            }
            catch (COMException)
            {
            }

            if (name == null || !WordExtensions.Contains(Path.GetExtension(name)))
            {
                continue;
            }

            object? running = null;
            try
            {
                rot.GetObject(batch[0], out running);
            }
            catch (COMException)
            {
            }

            if (running is Word.Document document)
            {
                yield return document;
            }
        }
    }

    private static T? Try<T>(Func<T> read)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is COMException or InvalidComObjectException or InvalidCastException)
        {
            return default;
        }
    }

    [DllImport("ole32.dll")]
    private static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);

    [DllImport("oleaut32.dll")]
    private static extern int GetActiveObject(ref Guid clsid, nint reserved, [MarshalAs(UnmanagedType.IUnknown)] out object unknown);

    [DllImport("ole32.dll")]
    private static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable rot);

    [DllImport("ole32.dll")]
    private static extern int CreateBindCtx(int reserved, out IBindCtx context);
}
