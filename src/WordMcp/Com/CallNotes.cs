namespace WordMcp.Com;

/// <summary>
/// 一次工具调用里值得告诉调用方、但不算失败的情况（例如粘贴成功了，剪贴板却没能恢复）。
/// 附在文字结果的末尾；只在 STA 线程上使用，每次调用开始时清空。
/// </summary>
internal static class CallNotes
{
    [ThreadStatic]
    private static List<string>? _notes;

    public static void Begin() => _notes = [];

    public static void Add(string note) => (_notes ??= []).Add(note);

    public static T AppendTo<T>(T result)
    {
        var notes = _notes ?? [];
        _notes = null;
        if (notes.Count == 0)
        {
            return result;
        }

        if (result is string text)
        {
            return (T)(object)$"{text}\n\nNote: {string.Join(" ", notes)}";
        }

        Console.Error.WriteLine("Note: " + string.Join(" ", notes));
        return result;
    }
}
