using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace DocxMcp.Word.Com;

/// <summary>
/// Fallback to reach a running Word when it is not (yet) in the Running Object
/// Table: Word only registers there once its window has lost focus, so a freshly
/// started Word is invisible to GetActiveObject. The document window
/// ("OpusApp" → "_WwF" → "_WwB" → "_WwG") exposes its Window object through
/// AccessibleObjectFromWindow(OBJID_NATIVEOM).
/// </summary>
[SupportedOSPlatform("windows")]
internal static unsafe partial class WordWindowLocator
{
    private const uint OBJID_NATIVEOM = 0xFFFFFFF0;

    [LibraryImport("user32.dll", EntryPoint = "FindWindowExW", StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint FindWindowEx(nint parent, nint childAfter, string? className, string? windowName);

    [LibraryImport("oleacc.dll")]
    private static partial int AccessibleObjectFromWindow(nint hwnd, uint objectId, in Guid riid, out nint ppv);

    /// <summary>Word.Application through the first Word document window, or null.</summary>
    public static DispatchObject? FindApplication()
    {
        nint top = 0;
        while ((top = FindWindowEx(0, top, "OpusApp", null)) != 0)
        {
            var wwf = FindWindowEx(top, 0, "_WwF", null);
            if (wwf == 0) continue;
            var wwb = FindWindowEx(wwf, 0, "_WwB", null);
            if (wwb == 0) continue;
            var wwg = FindWindowEx(wwb, 0, "_WwG", null);
            if (wwg == 0) continue;

            var hr = AccessibleObjectFromWindow(wwg, OBJID_NATIVEOM, OleNative.IID_IDispatch, out var ptr);
            if (hr < 0 || ptr == 0) continue;

            using var window = DispatchObject.Attach(ptr);
            return window.GetObject("Application");
        }
        return null;
    }
}
