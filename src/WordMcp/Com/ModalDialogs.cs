using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace WordMcp.Com;

/// <summary>
/// Word 弹出模态对话框时，对它的 COM 调用会一直挂起，直到对话框被关掉。
/// 判断依据沿用 pptmcp 在 PowerPoint 上实测过的做法：Word 主窗口（OpusApp）被禁用，同时有一个属于它的可见窗口。
/// 有的加载项平时就挂着几个可见的顶层窗口，所以判断调用期间新出现的对话框时要和调用开始时的窗口做差。
/// 只检测、不关闭：对话框可能是用户自己打开的，窗口本身看不出是谁引发的。
/// </summary>
internal static class ModalDialogs
{
    private const string FrameClass = "OpusApp";
    private const uint GaRootOwner = 3;

    public sealed record Dialog(nint Handle, string Title);

    /// <summary>挡住 Word 的对话框；没有时为 null。主窗口被禁用但找不到对话框时也返回 null，宁可漏报，不误拦调用。</summary>
    public static Dialog? Blocking() => Find(baseline: null).FirstOrDefault();

    /// <summary>当前 Word 的全部可见顶层窗口，作为一次调用的基线。</summary>
    public static HashSet<nint> Snapshot() => Windows().Where(w => w.Visible).Select(w => w.Handle).ToHashSet();

    /// <summary>基线之后出现、正挡住 Word 的对话框。</summary>
    public static List<Dialog> NewSince(HashSet<nint> baseline) => Find(baseline);

    private static List<Dialog> Find(HashSet<nint>? baseline)
    {
        var windows = Windows();
        var disabledFrames = windows.Where(w => w.Class == FrameClass && !w.Enabled).Select(w => w.Handle).ToHashSet();
        if (disabledFrames.Count == 0)
        {
            return [];
        }

        // EnumWindows 按 z 序从上到下，模态对话框在它的主窗口之上，排在前面
        return windows.Where(w => w.Visible && w.Enabled && w.Class != FrameClass && disabledFrames.Contains(w.RootOwner) &&
                (baseline == null || !baseline.Contains(w.Handle)))
            .Select(w => new Dialog(w.Handle, w.Title)).ToList();
    }

    private sealed record Window(nint Handle, string Class, string Title, bool Visible, bool Enabled, nint RootOwner);

    private static List<Window> Windows()
    {
        var processes = Process.GetProcessesByName("WINWORD").Select(p => (uint)p.Id).ToHashSet();
        var windows = new List<Window>();
        if (processes.Count == 0)
        {
            return windows;
        }

        EnumWindows((handle, _) =>
        {
            GetWindowThreadProcessId(handle, out var process);
            if (processes.Contains(process))
            {
                var name = new StringBuilder(256);
                GetClassName(handle, name, name.Capacity);
                var title = new StringBuilder(256);
                GetWindowText(handle, title, title.Capacity);
                windows.Add(new Window(handle, name.ToString(), title.ToString(), IsWindowVisible(handle), IsWindowEnabled(handle), GetAncestor(handle, GaRootOwner)));
            }

            return true;
        }, 0);
        return windows;
    }

    private delegate bool EnumWindowsProc(nint handle, nint parameter);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc callback, nint parameter);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(nint handle, out uint processId);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(nint handle, StringBuilder name, int maxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(nint handle, StringBuilder text, int maxCount);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(nint handle);

    [DllImport("user32.dll")]
    private static extern bool IsWindowEnabled(nint handle);

    [DllImport("user32.dll")]
    private static extern nint GetAncestor(nint handle, uint flags);
}
