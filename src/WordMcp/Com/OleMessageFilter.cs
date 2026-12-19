using System.Runtime.InteropServices;

namespace WordMcp.Com;

/// <summary>
/// Word 忙时（用户正在编辑文本、弹出菜单等）会以 RPC_E_CALL_REJECTED 拒绝调用。
/// 注册这个消息过滤器后，COM 会自动重试被拒绝的调用，而不是直接抛异常。
/// </summary>
[ComVisible(true)]
internal sealed class OleMessageFilter : IOleMessageFilter
{
    private const int ServerCallRetryLater = 2;
    private const int PendingMsgWaitDefProcess = 2;
    private const int RetryIntervalMs = 100;
    private const int MaxRetryMs = 30_000;

    public static void Register() => CoRegisterMessageFilter(new OleMessageFilter(), out _);

    public static void Revoke() => CoRegisterMessageFilter(null, out _);

    int IOleMessageFilter.HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo) => 0;

    int IOleMessageFilter.RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType) =>
        dwRejectType == ServerCallRetryLater && dwTickCount < MaxRetryMs ? RetryIntervalMs : -1;

    int IOleMessageFilter.MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType) => PendingMsgWaitDefProcess;

    [DllImport("ole32.dll")]
    private static extern int CoRegisterMessageFilter(IOleMessageFilter? newFilter, out IOleMessageFilter? oldFilter);
}

[ComImport]
[Guid("00000016-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IOleMessageFilter
{
    [PreserveSig]
    int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);

    [PreserveSig]
    int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);

    [PreserveSig]
    int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
