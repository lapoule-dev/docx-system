using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace DocxMcp.Word.Com;

/// <summary>OLE / COM entry points used by the Word automation layer (AOT-safe LibraryImport).</summary>
[SupportedOSPlatform("windows")]
internal static unsafe partial class OleNative
{
    public const uint COINIT_MULTITHREADED = 0x0;
    public const uint CLSCTX_LOCAL_SERVER = 0x4;
    public const uint LOCALE_USER_DEFAULT = 0x0400;

    public const int S_OK = 0;
    public const int S_FALSE = 1;
    public const int RPC_E_CHANGED_MODE = unchecked((int)0x80010106);
    public const int RPC_E_CALL_REJECTED = unchecked((int)0x80010001);
    public const int RPC_E_SERVERCALL_RETRYLATER = unchecked((int)0x8001010A);
    public const int MK_E_UNAVAILABLE = unchecked((int)0x800401E3);
    public const int DISP_E_EXCEPTION = unchecked((int)0x80020009);
    public const int DISP_E_PARAMNOTFOUND = unchecked((int)0x80020004);

    public static readonly Guid IID_IUnknown = new("00000000-0000-0000-C000-000000000046");
    public static readonly Guid IID_IDispatch = new("00020400-0000-0000-C000-000000000046");

    [LibraryImport("ole32.dll")]
    public static partial int CoInitializeEx(nint reserved, uint coInit);

    [LibraryImport("ole32.dll")]
    public static partial void CoUninitialize();

    [LibraryImport("ole32.dll", StringMarshalling = StringMarshalling.Utf16)]
    public static partial int CLSIDFromProgID(string progId, out Guid clsid);

    [LibraryImport("ole32.dll")]
    public static partial int CoCreateInstance(in Guid rclsid, nint outer, uint clsContext, in Guid riid, out nint ppv);

    [LibraryImport("oleaut32.dll")]
    public static partial int GetActiveObject(in Guid rclsid, nint reserved, out nint ppunk);

    [LibraryImport("oleaut32.dll")]
    public static partial int VariantClear(Variant* variant);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool SetForegroundWindow(nint hwnd);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool ShowWindow(nint hwnd, int cmdShow);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool IsIconic(nint hwnd);

    public const int SW_RESTORE = 9;

    // ── IUnknown through the vtable ──

    public static int QueryInterface(nint unknown, in Guid iid, out nint result)
    {
        var vtbl = *(nint**)unknown;
        nint ppv = 0;
        Guid id = iid;
        var hr = ((delegate* unmanaged<nint, Guid*, nint*, int>)vtbl[0])(unknown, &id, &ppv);
        result = ppv;
        return hr;
    }

    public static uint AddRef(nint unknown)
    {
        var vtbl = *(nint**)unknown;
        return ((delegate* unmanaged<nint, uint>)vtbl[1])(unknown);
    }

    public static uint Release(nint unknown)
    {
        var vtbl = *(nint**)unknown;
        return ((delegate* unmanaged<nint, uint>)vtbl[2])(unknown);
    }
}

/// <summary>Raised when a COM call fails.</summary>
public class ComCallException : Exception
{
    public int HResult32 { get; }

    public ComCallException(string message, int hresult) : base(message)
    {
        HResult32 = hresult;
        HResult = hresult;
    }
}

/// <summary>Word kept rejecting calls (modal dialog open, user typing, document busy).</summary>
public sealed class WordBusyException : ComCallException
{
    public WordBusyException(string member, int hresult)
        : base($"Microsoft Word is busy and rejected '{member}' (a dialog may be open). Close it and retry.", hresult)
    {
    }
}
