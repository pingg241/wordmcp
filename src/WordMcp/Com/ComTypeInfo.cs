using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace WordMcp.Com;

/// <summary>从 IDispatch 的类型信息读出 COM 对象的类型名和成员列表。</summary>
internal static class ComTypeInfo
{
    private const short FuncFlagRestricted = 0x1;
    private const short FuncFlagHidden = 0x40;

    private static readonly HashSet<string> DispatchPlumbing = new(StringComparer.Ordinal)
    {
        "QueryInterface", "AddRef", "Release", "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke",
    };

    /// <summary>COM 对象的类型名（Shape、Series……）；读不到类型信息时为 "Object"。</summary>
    public static string TypeName(object obj)
    {
        try
        {
            if (obj is IDispatchInfo dispatch && dispatch.GetTypeInfo(0, 0, out var typeInfo) == 0)
            {
                typeInfo.GetDocumentation(-1, out var name, out _, out _, out _);
                return name;
            }
        }
        catch (Exception ex) when (ex is COMException or InvalidCastException)
        {
        }

        return "Object";
    }

    /// <summary>对象公开的属性和方法（隐藏、受限的成员和 IDispatch 本身的方法不算），按名称排序。</summary>
    public static List<Member> Members(object obj)
    {
        if (obj is not IDispatchInfo dispatch || dispatch.GetTypeInfo(0, 0, out var typeInfo) != 0)
        {
            return [];
        }

        var members = new Dictionary<string, Member>(StringComparer.Ordinal);
        typeInfo.GetTypeAttr(out var attrPtr);
        try
        {
            var attr = Marshal.PtrToStructure<TYPEATTR>(attrPtr);
            for (var i = 0; i < attr.cFuncs; i++)
            {
                typeInfo.GetFuncDesc(i, out var funcPtr);
                try
                {
                    var func = Marshal.PtrToStructure<FUNCDESC>(funcPtr);
                    if ((func.wFuncFlags & (FuncFlagRestricted | FuncFlagHidden)) != 0)
                    {
                        continue;
                    }

                    var names = new string[1];
                    typeInfo.GetNames(func.memid, names, 1, out _);
                    if (DispatchPlumbing.Contains(names[0]))
                    {
                        continue;
                    }

                    var member = members.TryGetValue(names[0], out var existing) ? existing : members[names[0]] = new Member(names[0]);
                    switch (func.invkind)
                    {
                        case INVOKEKIND.INVOKE_FUNC:
                            member.IsMethod = true;
                            member.MethodParams = func.cParams;
                            break;
                        case INVOKEKIND.INVOKE_PROPERTYGET:
                            member.CanGet = true;
                            member.GetParams = func.cParams;
                            break;
                        default:
                            member.CanSet = true;
                            break;
                    }
                }
                finally
                {
                    typeInfo.ReleaseFuncDesc(funcPtr);
                }
            }
        }
        finally
        {
            typeInfo.ReleaseTypeAttr(attrPtr);
        }

        return members.Values.OrderBy(m => m.Name, StringComparer.Ordinal).ToList();
    }

    public sealed class Member(string name)
    {
        public string Name { get; } = name;
        public bool CanGet { get; set; }
        public bool CanSet { get; set; }
        public bool IsMethod { get; set; }
        public int GetParams { get; set; }
        public int MethodParams { get; set; }
    }
}

/// <summary>只声明 IDispatch 的前两个方法，用于读取类型信息；不通过它调用成员。</summary>
[ComImport]
[Guid("00020400-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IDispatchInfo
{
    [PreserveSig]
    int GetTypeInfoCount(out int count);

    [PreserveSig]
    int GetTypeInfo(int index, int lcid, out ITypeInfo typeInfo);
}
