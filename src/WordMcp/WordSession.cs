using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using WordMcp.Com;

namespace WordMcp;

/// <summary>
/// 所有 Word 访问的唯一入口：把工作排到 STA 线程执行，统一超时、异常转换、撤销分组和 COM 引用释放。
/// </summary>
public sealed class WordSession : IDisposable
{
    private static readonly TimeSpan DefaultTimeout = TimeSpan.FromSeconds(60);

    // 退出时关掉自己启动的 Word 最多等这么久，卡住就算了
    private static readonly TimeSpan QuitTimeout = TimeSpan.FromSeconds(5);

    // 调用进行中多久检查一次对话框；新出现的对话框停留多久算是被本次调用卡住
    private static readonly TimeSpan DialogPoll = TimeSpan.FromMilliseconds(500);
    private static readonly TimeSpan DialogGrace = TimeSpan.FromSeconds(2);

    private const int RpcECallRejected = unchecked((int)0x80010001);
    private const int RpcEServerUnavailable = unchecked((int)0x800706BA);
    private const int RpcEDisconnected = unchecked((int)0x80010108);

    private readonly StaThread _sta = new("Word-STA");

    // 当前文档（对象和 FullName）、本服务启动的 Word 进程。只在 STA 线程上读写，无需加锁。
    // 未保存的文档有时会读出空的 Name/FullName，所以同时按对象本身认当前文档
    private string? _current;
    private Word.Document? _currentDocument;
    private (int Id, DateTime Start)? _launched;

    /// <summary>
    /// 在 STA 线程上执行。<paramref name="launch"/> 为 false 时 Word 没在运行就传入 null，不替用户启动 Word。
    /// </summary>
    public async Task<T> RunAsync<T>(Func<Word.Application?, T> work, CancellationToken cancellationToken = default,
        bool launch = true, TimeSpan? timeout = null)
    {
        // Word 开着模态对话框时调用会一直挂起，直接说明原因
        if (ModalDialogs.Blocking() is { } open)
        {
            throw new McpException($"Word is showing a dialog{(open.Title.Length > 0 ? $" ('{open.Title}')" : "")}. Ask the user to close it, then retry.");
        }

        // 轮到本次调用、真正开始执行时记下当时已有的窗口；排队期间出现的对话框与本次调用无关
        var started = new TaskCompletionSource<HashSet<nint>>(TaskCreationOptions.RunContinuationsAsynchronously);
        using var abandon = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        var task = _sta.InvokeAsync(() =>
        {
            started.TrySetResult(ModalDialogs.Snapshot());
            return Execute(() => work(Acquire(launch)));
        }, abandon.Token);

        var limit = timeout ?? DefaultTimeout;
        try
        {
            return await Watch(task, started.Task, limit, cancellationToken);
        }
        catch (TimeoutException)
        {
            abandon.Cancel();
            throw new McpException(
                $"Word did not respond within {limit.TotalSeconds:0}s. Ask the user to check Word for an open dialog or a busy add-in; " +
                "the operation may still complete afterwards.");
        }
        catch (OperationCanceledException)
        {
            abandon.Cancel();
            throw;
        }
    }

    /// <summary>
    /// 解析目标文档后执行。给出 <paramref name="undo"/> 时整个操作在 Word 里合并成一个撤销步骤，用户按一次 Ctrl+Z 即可撤回。
    /// </summary>
    public Task<T> RunAsync<T>(string? document, Func<Word.Document, T> work, CancellationToken cancellationToken = default,
        string? undo = null, TimeSpan? timeout = null) =>
        RunAsync(_ =>
        {
            var target = Resolve(document);

            // 修订模式开着时，排版类的修改（改表格、改格式）也会记成修订，模型常没意识到，最后交出一堆多余的修订
            var tracking = undo != null && Wd.Try(() => target.TrackRevisions);
            var revisionsBefore = tracking ? Wd.Try(() => target.Revisions.Count) : 0;
            var result = undo == null ? work(target) : WithUndo(target, undo, () => work(target));
            if (tracking && result is string text && Wd.Try(() => target.Revisions.Count) - revisionsBefore is > 0 and var added)
            {
                result = (T)(object)$"{text} (Track changes is on: recorded as {added} revision(s).)";
            }

            // 另存为会改变 FullName，所以每次结束都刷新；文档已被关闭时读取会失败，当前文档随之清空
            _current = Wd.Try(() => target.FullName);
            _currentDocument = _current == null ? null : target;
            return result;
        }, cancellationToken, timeout: timeout);

    private static T WithUndo<T>(Word.Document document, string label, Func<T> work)
    {
        var record = Wd.Try(() => document.Application.UndoRecord);
        var name = $"AI: {label}";
        if (record == null || Wd.Try(() => { record.StartCustomRecord(name.Length > 64 ? name[..64] : name); return true; }) != true)
        {
            return work();
        }

        // 出错时撤掉这次调用做了一半的改动，模型看到报错就能当作什么都没发生、放心重试
        var before = Fingerprint(document);
        var ended = false;
        try
        {
            return work();
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            ended = true;
            var message = e is McpException ? e.Message : $"{e.GetType().Name}: {e.Message}";
            // 工具自己已经清理干净（见 CleanedUp）时不再碰撤销
            var outcome = (e.Data.Contains(CleanedUpKey) ? EndRecord(record) : Rollback(document, record, before))
                ? " (Everything this call changed was undone; the document is as before.)"
                : " (Some changes made before the error may remain; check with read_document, or call undo.)";
            throw new McpException(message + outcome, e);
        }
        finally
        {
            if (!ended)
            {
                Wd.Try(() => { record.EndCustomRecord(); return true; });
            }
        }
    }

    private const string CleanedUpKey = "WordMcp.CleanedUp";

    /// <summary>
    /// 工具在出错时自己撤掉了已做的改动（Word 中途结束了自定义撤销记录、不能靠撤销回滚的操作，如插入图表后设置选项），
    /// 用它标记异常，报错里照样告诉模型文档没变。
    /// </summary>
    public static Exception CleanedUp(Exception e)
    {
        e.Data[CleanedUpKey] = true;
        return e;
    }

    private static bool EndRecord(Word.UndoRecord record)
    {
        Wd.Try(() => { record.EndCustomRecord(); return true; });
        return true;
    }

    /// <summary>
    /// 撤掉出错的这次调用的改动，确认回到了调用前的状态（指纹一致）才返回 true。
    /// Word 不给撤销栈深度，空的自定义记录不进撤销栈（撤一步会撤到上一次调用），所以先在记录里插入一个零宽字符
    /// （不删：插入再删除会被 Word 抵消成空记录），保证撤一步正好撤掉本次调用。
    /// 有些操作（读写图表等）会让 Word 中途结束自定义记录，之后撤销栈的步数对不上（实测一步撤到了文档最开始），
    /// 这时不碰撤销，宁可留着半截改动也不能撤掉之前的调用；撤了一步发现指纹不对也重做回去。
    /// </summary>
    private static bool Rollback(Word.Document document, Word.UndoRecord record, string? before)
    {
        var recording = Wd.Try(() => record.IsRecordingCustomRecord) == true;
        var marked = recording && Wd.Try(() =>
        {
            var end = document.Content.End - 1;
            document.Range(end, end).InsertAfter(((char)0x200B).ToString());
            return true;
        }) == true;
        Wd.Try(() => { record.EndCustomRecord(); return true; });
        if (!recording)
        {
            // 记录被 Word 中途结束了（比如样式探测开过临时文档）：不撤销；多半出错前什么都还没改，指纹一致就照实说文档没变
            return before != null && Fingerprint(document) == before;
        }

        if (!marked || before == null || Wd.Try(() => document.Undo(1)) != true)
        {
            return false;
        }

        if (Fingerprint(document) == before)
        {
            return true;
        }

        Wd.Try(() => document.Redo(1));
        return false;
    }

    /// <summary>文档的粗略指纹：正文长度和各类对象的个数。用来判断撤销是否刚好回到了调用前。</summary>
    private static string? Fingerprint(Word.Document document) => Wd.Try(() =>
        $"{document.Content.End}|{document.InlineShapes.Count}|{document.Shapes.Count}|{document.Tables.Count}|" +
        $"{document.Comments.Count}|{document.Sections.Count}|{document.Fields.Count}");

    public void SetCurrent(Word.Document document)
    {
        _current = document.FullName;
        _currentDocument = document;
    }

    public bool IsCurrent(Word.Document document) =>
        ReferenceEquals(document, _currentDocument) ||
        Wd.Try(() => document.FullName) is { Length: > 0 } name && string.Equals(name, _current, StringComparison.OrdinalIgnoreCase);

    /// <summary>当前可以接上的 Word；没有在运行时按 <paramref name="launch"/> 决定是否启动一个（可见的）。</summary>
    private Word.Application? Acquire(bool launch)
    {
        var running = WordInstances.Find();
        if (running.Count > 0)
        {
            return running[0];
        }

        if (!launch)
        {
            return null;
        }

        var app = new Word.Application { Visible = true };
        var processes = Process.GetProcessesByName("WINWORD");
        _launched = processes.Length == 1 && StartTime(processes[0]) is { } start ? (processes[0].Id, start) : null;
        return app;
    }

    /// <summary>所有 Word 实例里打开的文档（不含受保护视图窗口）。</summary>
    public static List<Word.Document> AllDocuments()
    {
        var documents = new List<Word.Document>();
        foreach (var app in WordInstances.Find())
        {
            foreach (Word.Document d in app.Documents)
            {
                documents.Add(d);
            }
        }

        return documents;
    }

    /// <summary>
    /// 优先级：显式指定 → 当前文档 → 唯一打开的 → Word 的活动文档。
    /// </summary>
    public Word.Document Resolve(string? document)
    {
        var documents = AllDocuments();

        if (!string.IsNullOrWhiteSpace(document))
        {
            // "2" 和 "#2" 都是 list_documents 里的序号（Word 偶尔读不出新文档的名字，只能按序号指定）
            if (int.TryParse(document.Trim().TrimStart('#'), out var index) && index >= 1 && index <= documents.Count)
            {
                return Select(documents[index - 1]);
            }

            foreach (var d in documents)
            {
                if (Matches(d, document))
                {
                    return Select(d);
                }
            }

            throw new McpException($"Document '{document}' is not open. Open documents: {ListNames(documents)}");
        }

        if ((_current != null || _currentDocument != null) && documents.FirstOrDefault(IsCurrent) is { } current)
        {
            return current;
        }

        switch (documents.Count)
        {
            case 0:
                throw new McpException("No document is open. Call open_document or create_document first.");
            case 1:
                return Select(documents[0]);
        }

        if (Wd.Try(() => documents[0].Application.ActiveDocument) is { } active)
        {
            return Select(active);
        }

        throw new McpException($"Several documents are open; pass `document` (name, path or index). Open documents: {ListNames(documents)}");
    }

    private Word.Document Select(Word.Document document)
    {
        SetCurrent(document);
        return document;
    }

    private static bool Matches(Word.Document d, string query) =>
        string.Equals(Wd.Name(d), query, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(d.FullName, query, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(d.FullName, NormalizedPath(query), StringComparison.OrdinalIgnoreCase) ||
        string.Equals(d.Name, query, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(Path.GetFileNameWithoutExtension(d.Name), query, StringComparison.OrdinalIgnoreCase);

    // 模型常写 E:/docs/a.docx，Word 的 FullName 是 E:\docs\a.docx：带分隔符的查询按完整路径规范后再比
    private static string? NormalizedPath(string query)
    {
        if (query.IndexOfAny(['/', '\\']) < 0)
        {
            return null;
        }

        try
        {
            return Path.GetFullPath(query);
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return null;
        }
    }

    private static string ListNames(List<Word.Document> documents) =>
        documents.Count == 0 ? "(none)" : string.Join(", ", documents.Select((d, i) => Wd.Name(d) is { Length: > 0 } name ? name : $"#{i + 1} (unnamed)"));

    /// <summary>
    /// 等调用完成，期间每 0.5 秒检查一次对话框和总时长。执行中出现、停留超过一小段时间的对话框会让本次调用一直等下去：
    /// 它可能是这次操作引发的（Word 报错），也可能是用户或加载项同时打开的，分不清归属，所以不替用户关，直接告诉调用方，免得空等到超时。
    /// </summary>
    private static async Task<T> Watch<T>(Task<T> task, Task<HashSet<nint>> started, TimeSpan limit, CancellationToken cancellationToken)
    {
        var elapsed = Stopwatch.StartNew();
        var firstSeen = new Dictionary<nint, TimeSpan>();
        while (await System.Threading.Tasks.Task.WhenAny(task, System.Threading.Tasks.Task.Delay(DialogPoll, cancellationToken)) != task)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (started.IsCompleted)
            {
                foreach (var dialog in ModalDialogs.NewSince(started.Result))
                {
                    firstSeen.TryAdd(dialog.Handle, elapsed.Elapsed);
                    if (elapsed.Elapsed - firstSeen[dialog.Handle] >= DialogGrace)
                    {
                        throw new McpException(
                            $"Word is showing a dialog{(dialog.Title.Length > 0 ? $" ('{dialog.Title}')" : "")} and this call is waiting on it. " +
                            "It may come from this operation (an error Word reports) or from the user. Ask the user to look at Word and close it; " +
                            "the operation then finishes or fails on its own, so check the result afterwards.");
                    }
                }
            }

            if (elapsed.Elapsed > limit)
            {
                throw new TimeoutException();
            }
        }

        return await task;
    }

    /// <summary>在 STA 线程上执行一次调用：异常转成给模型看的说明，结果附上调用中记下的提示，结束时释放 COM 引用。</summary>
    private static T Execute<T>(Func<T> work)
    {
        CallNotes.Begin();
        try
        {
            return CallNotes.AppendTo(Invoke(work));
        }
        catch (McpException)
        {
            throw;
        }
        catch (COMException ex)
        {
            throw new McpException(DescribeComError(ex), ex);
        }
        catch (Exception ex)
        {
            throw new McpException($"{ex.GetType().Name}: {ex.Message}", ex);
        }
        finally
        {
            ReleaseComObjects();
        }
    }

    // 单独一个不内联的方法：返回后本次调用的 RCW 都不再被栈引用，随后的 GC 才能真正释放它们。
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static T Invoke<T>(Func<T> work) => work();

    internal static string DescribeComError(COMException ex) => ex.HResult switch
    {
        RpcECallRejected => "Word is busy (the user may be typing or a menu is open). Retry in a moment.",
        RpcEServerUnavailable or RpcEDisconnected => "Word stopped responding or was closed during the call. Retry; Word restarts if needed.",
        _ => $"Word error 0x{ex.HResult:X8}: {ex.Message.Trim()}",
    };

    // 不缓存 Application：每次调用都重新获取，结束后释放全部 COM 引用，
    // 这样用户关闭 Word 时不会因为我们持有引用而残留后台进程。
    private static void ReleaseComObjects()
    {
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    /// <summary>服务退出：自己启动的 Word 如果没有对话框、也没有打开的文档，就让它退出，不在后台留一个空的 Word。</summary>
    private void QuitIfIdle()
    {
        if (_launched is not { } launched || ModalDialogs.Blocking() != null)
        {
            return;
        }

        // Application 上读不到进程号：只在我们启动的进程是唯一的 Word 时动手，这时接上的一定是它
        var running = Process.GetProcessesByName("WINWORD");
        if (running.Length != 1 || running[0].Id != launched.Id || StartTime(running[0]) != launched.Start)
        {
            return;
        }

        foreach (var app in WordInstances.Find())
        {
            Wd.Try(() =>
            {
                if (app.Documents.Count == 0)
                {
                    app.Quit();
                }

                return true;
            });
        }
    }

    private static DateTime? StartTime(Process process)
    {
        try
        {
            return process.StartTime;
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception)
        {
            return null;
        }
    }

    public void Dispose()
    {
        var quit = _sta.InvokeAsync(() =>
        {
            QuitIfIdle();
            return true;
        });
        System.Threading.Tasks.Task.WaitAny([quit], QuitTimeout);
        _sta.Dispose();
    }
}
