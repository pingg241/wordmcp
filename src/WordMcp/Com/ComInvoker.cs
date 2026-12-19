using System.Globalization;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordMcp.Com;

/// <summary>
/// 按路径后期绑定访问 Word 对象模型，作为专用工具之外的兜底通道。
/// 路径形如 Paragraphs(3).Range.Font.Size、Tables(1).Cell(2,3).Shading.BackgroundPatternColor，括号内参数为 JSON 字面量；
/// 以 Application 开头时从应用对象出发，以 Selection 开头时从当前选区出发，否则从当前文档出发。
/// 沿用 pptmcp 的实现（ComInvoker）。
/// </summary>
internal sealed class ComInvoker(Word.Application app, Func<Word.Document> document)
{
    private const int DispEBadParamCount = unchecked((int)0x8002000E);
    private const int DispEMemberNotFound = unchecked((int)0x80020003);
    private const int DispEUnknownName = unchecked((int)0x80020006);
    private const int MaxArrayItems = 200;

    // IDispatch 调用携带的 LCID：en-US 在任何语言版本下都可用
    private static readonly CultureInfo DispatchCulture = CultureInfo.GetCultureInfo("en-US");

    private const BindingFlags GetOrCall = BindingFlags.GetProperty | BindingFlags.InvokeMethod;

    // 能执行宏/代码、打开外部程序或直接退出 Word 的成员，默认禁止
    private static readonly HashSet<string> Blocked = new(StringComparer.OrdinalIgnoreCase)
    {
        "Run", "VBE", "VBProject", "Quit", "Follow", "FollowHyperlink", "COMAddIns", "AddIns", "Shell", "RunAutoMacro", "MailMerge",
    };

    public static bool AllowUnsafe => Environment.GetEnvironmentVariable("WORDMCP_ALLOW_UNSAFE_COM") == "1";

    /// <summary>求值路径；路径中出现的方法会被调用（如 Paragraphs(1).Range.InsertParagraphAfter()）。</summary>
    public object? Get(string path) => Describe(Evaluate(path));

    public object? Set(string path, JsonElement value)
    {
        var (root, segments) = Parse(path);
        if (segments.Count == 0)
        {
            throw new McpException("set needs a property path, e.g. Paragraphs(1).Range.Font.Size.");
        }

        var target = Walk(root, segments.Take(segments.Count - 1))
            ?? throw new McpException($"The object holding '{segments[^1].Name}' is null.");
        var last = segments[^1];
        CheckAllowed(last.Name);
        var converted = Convert(value);
        var indexArgs = last.Args.Select(Convert).ToArray();

        // 模型常把数字写成字符串（"841.9"）。数值属性收到字符串时 Word 按界面单位（厘米）解析，报错或悄悄设错：
        // 属性当前是数值就按数值传；文本属性保持字符串（"007" 不能变成 7）
        if (converted is string text && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
            Wd.Try(() => Invoke(target, last.Name, BindingFlags.GetProperty, indexArgs)) is int or short or long or float or double or decimal or byte or Enum)
        {
            converted = number == Math.Floor(number) && Math.Abs(number) < int.MaxValue ? (int)number : number;
        }

        object?[] args = [.. indexArgs, converted];

        try
        {
            Invoke(target, last.Name, BindingFlags.SetProperty, args);
        }
        catch (COMException) when (converted != null && Marshal.IsComObject(converted))
        {
            // 对象类型的属性（如 Style、ListTemplate）需要按引用赋值
            Invoke(target, last.Name, BindingFlags.PutRefDispProperty, args);
        }

        return Describe(Wd.Try(() => Walk(root, segments)));
    }

    public object Members(string path)
    {
        var target = Evaluate(path) ?? throw new McpException($"'{path}' is null.");
        if (!Marshal.IsComObject(target))
        {
            throw new McpException($"'{path}' is a plain value ({Describe(target)}), not an object.");
        }

        var members = ComTypeInfo.Members(target);
        var type = ComTypeInfo.TypeName(target);
        var properties = members.Where(m => m.CanGet || m.CanSet).Select(m => new
        {
            name = m.Name,
            settable = m.CanSet ? true : (bool?)null,
            parameters = m.GetParams > 0 ? m.GetParams : (int?)null,
            value = m.CanGet && m.GetParams == 0 ? TryValue(target, m.Name) : null,
        });
        var methods = members.Where(m => m.IsMethod).Select(m => new { name = m.Name, parameters = m.MethodParams });
        return new { type, properties, methods };
    }

    /// <summary>列成员时读取属性值；对当前对象不适用的属性会报各种错误，一律跳过。</summary>
    private static object? TryValue(object target, string name)
    {
        // 读这些属性有副作用（WordOpenXML 很大、Information 要排版）或很慢，列成员时不读
        if (name is "WordOpenXML" or "XML" or "FormattedText" or "EnhMetaFileBits")
        {
            return null;
        }

        try
        {
            return Summarize(Invoke(target, name, BindingFlags.GetProperty, []));
        }
        catch (Exception ex) when (ex is COMException or ArgumentException or NotImplementedException or InvalidCastException or
            McpException or TargetParameterCountException or MissingMethodException)
        {
            return null;
        }
    }

    private object? Evaluate(string path)
    {
        var (root, segments) = Parse(path);
        return Walk(root, segments);
    }

    private (object Root, List<PathSegment> Segments) Parse(string path)
    {
        var segments = PathSegment.Parse(path);
        if (segments.Count > 0 && segments[0].Args.Length == 0)
        {
            if (segments[0].Name.Equals("Application", StringComparison.OrdinalIgnoreCase))
            {
                return (app, segments.Skip(1).ToList());
            }

            if (segments[0].Name.Equals("Selection", StringComparison.OrdinalIgnoreCase))
            {
                return (app.Selection, segments.Skip(1).ToList());
            }

            if (segments[0].Name.Equals("Document", StringComparison.OrdinalIgnoreCase) ||
                segments[0].Name.Equals("ActiveDocument", StringComparison.OrdinalIgnoreCase))
            {
                return (document(), segments.Skip(1).ToList());
            }
        }

        return (document(), segments);
    }

    private object? Walk(object root, IEnumerable<PathSegment> segments)
    {
        object? current = root;
        var walked = new List<string>();
        foreach (var segment in segments)
        {
            if (current == null)
            {
                throw new McpException($"'{string.Join('.', walked)}' is null, cannot read '{segment.Name}'.");
            }

            current = GetMember(current, segment);
            walked.Add(segment.Name);
        }

        return current;
    }

    private object? GetMember(object target, PathSegment segment)
    {
        CheckAllowed(segment.Name);
        var args = segment.Args.Select(Convert).ToArray();
        try
        {
            return Invoke(target, segment.Name, GetOrCall, args);
        }
        catch (Exception ex) when (args.Length > 0 && IsArgumentMismatch(ex))
        {
            // VBA 风格的 Paragraphs(2)：先取集合，再用参数调用其默认成员 Item
            var collection = Invoke(target, segment.Name, GetOrCall, [])
                ?? throw new McpException($"'{segment.Name}' is null.");
            return Invoke(collection, "Item", GetOrCall, args);
        }
    }

    private static object? Invoke(object target, string name, BindingFlags flags, object?[] args)
    {
        try
        {
            return InvokeRaw(target, name, flags, args);
        }
        catch (COMException ex) when (ex.HResult is DispEUnknownName or DispEMemberNotFound && args.Length == 0)
        {
            throw new McpException($"'{name}' is not a member of {ComTypeInfo.TypeName(target)}. Use action=members to list its members.");
        }
    }

    // InvokeMember 会把 COM 错误包进 TargetInvocationException，解包后再抛
    private static object? InvokeRaw(object target, string name, BindingFlags flags, object?[] args)
    {
        try
        {
            return target.GetType().InvokeMember(name, flags, null, target, args, DispatchCulture);
        }
        catch (TargetInvocationException ex) when (ex.InnerException != null)
        {
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
            throw;
        }
    }

    private static bool IsArgumentMismatch(Exception ex) =>
        ex is TargetParameterCountException or MissingMethodException ||
        ex is COMException { HResult: DispEBadParamCount or DispEMemberNotFound or DispEUnknownName };

    private static void CheckAllowed(string name)
    {
        if (Blocked.Contains(name) && !AllowUnsafe)
        {
            throw new McpException(
                $"'{name}' is blocked because it can run macros/external programs or quit Word. " +
                "Set environment variable WORDMCP_ALLOW_UNSAFE_COM=1 for the server to allow it.");
        }
    }

    /// <summary>JSON 参数 → COM 参数。null 表示跳过该可选参数；以 "=" 开头的字符串是指向对象的路径（"==" 转义为字面 "="）。</summary>
    private object? Convert(JsonElement element) => element.ValueKind switch
    {
        JsonValueKind.String => element.GetString() is var s && s!.StartsWith("==", StringComparison.Ordinal) ? s[1..]
            : s.StartsWith('=') ? Evaluate(s[1..])
            : s,
        JsonValueKind.Number => element.TryGetInt32(out var i) ? i : element.GetDouble(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Null => Missing.Value,
        JsonValueKind.Array => element.EnumerateArray().Select(Convert).ToArray(),
        _ => throw new McpException($"Unsupported argument {element.GetRawText()}; use numbers, strings, booleans, null or arrays."),
    };

    private static object? Describe(object? value) => value switch
    {
        null => null,
        Missing => null,
        string s => Wd.Truncate(s, 4000),
        bool or int or short or long or float or double or decimal or byte => value,
        Enum e => System.Convert.ToInt64(e, CultureInfo.InvariantCulture),
        DateTime d => d.ToString("o", CultureInfo.InvariantCulture),
        Array array => array.Cast<object?>().Take(MaxArrayItems).Select(Describe).ToList(),
        _ when Marshal.IsComObject(value) => DescribeObject(value),
        _ => value.ToString(),
    };

    /// <summary>COM 对象只给类型名和几个常用的标识属性，避免把整棵对象树倒出来。</summary>
    private static Dictionary<string, object?> DescribeObject(object obj)
    {
        var type = ComTypeInfo.TypeName(obj);
        var result = new Dictionary<string, object?> { ["$type"] = type };
        var names = Wd.Try(() => ComTypeInfo.Members(obj).Where(m => m.CanGet && m.GetParams == 0).Select(m => m.Name).ToHashSet()) ?? [];
        foreach (var name in new[] { "Name", "NameLocal", "Index", "Count", "Start", "End", "Text" })
        {
            if (name == "Text" && type is "Document")
            {
                continue;
            }

            if (names.Contains(name) && Wd.Try(() => Invoke(obj, name, BindingFlags.GetProperty, [])) is { } v && v is string or int or float or double or bool)
            {
                result[char.ToLowerInvariant(name[0]) + name[1..]] = v is string text ? Wd.Truncate(text, 200) : v;
            }
        }

        return result;
    }

    private static object? Summarize(object? value) =>
        value != null && Marshal.IsComObject(value) ? $"({ComTypeInfo.TypeName(value)})" : Describe(value);
}
