using System.Collections.Concurrent;

namespace WordMcp.Com;

/// <summary>
/// 专用 STA 线程。Word 的 COM 对象只能在创建它的单线程套间里使用，
/// 所以所有 COM 调用都排队到这一个线程上串行执行。
/// </summary>
internal sealed class StaThread : IDisposable
{
    private readonly BlockingCollection<Action> _queue = new();
    private readonly Thread _thread;

    public StaThread(string name)
    {
        _thread = new Thread(Run) { IsBackground = true, Name = name };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
    }

    /// <summary>
    /// 排队执行。轮到它时调用方已经放弃（超时或取消）就不再执行：否则 Word 卡在对话框上时排起的工作，
    /// 会在对话框关掉之后突然全部执行。
    /// </summary>
    public Task<T> InvokeAsync<T>(Func<T> func, CancellationToken cancellationToken = default)
    {
        var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        _queue.Add(() =>
        {
            if (cancellationToken.IsCancellationRequested)
            {
                tcs.SetCanceled(cancellationToken);
                return;
            }

            try
            {
                tcs.SetResult(func());
            }
            catch (Exception ex)
            {
                tcs.SetException(ex);
            }
        });
        return tcs.Task;
    }

    private void Run()
    {
        OleMessageFilter.Register();
        try
        {
            foreach (var action in _queue.GetConsumingEnumerable())
            {
                action();
            }
        }
        finally
        {
            OleMessageFilter.Revoke();
        }
    }

    public void Dispose()
    {
        _queue.CompleteAdding();
        _thread.Join(TimeSpan.FromSeconds(10));
    }
}
