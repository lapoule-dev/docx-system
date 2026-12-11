using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace DocxMcp.Word.Com;

/// <summary>
/// Late-bound IDispatch wrapper, NativeAOT-compatible: calls go through the
/// vtable with unmanaged function pointers, no built-in COM interop, no
/// <c>dynamic</c>, no Office PIA.
///
/// Holds one COM reference, released by <see cref="Dispose"/>. Objects are not
/// finalized: Word proxies must be released on the COM thread, so callers use
/// <see cref="ComScope"/> to release everything they obtained.
/// </summary>
[SupportedOSPlatform("windows")]
public sealed unsafe class DispatchObject : IDisposable
{
    private const ushort DISPATCH_METHOD = 0x1;
    private const ushort DISPATCH_PROPERTYGET = 0x2;
    private const ushort DISPATCH_PROPERTYPUT = 0x4;
    private const int DISPID_PROPERTYPUT = -3;

    /// <summary>How long a call keeps retrying while Word rejects it.</summary>
    public static TimeSpan BusyTimeout { get; set; } = TimeSpan.FromSeconds(15);

    private nint _ptr;
    private readonly Dictionary<string, int> _dispIds = new(StringComparer.OrdinalIgnoreCase);

    private DispatchObject(nint ptr) => _ptr = ptr;

    internal nint Pointer => _ptr != 0 ? _ptr : throw new ObjectDisposedException(nameof(DispatchObject));

    /// <summary>
    /// Wrap an IUnknown/IDispatch pointer. Takes a new reference (QueryInterface);
    /// the caller keeps its own.
    /// </summary>
    internal static DispatchObject FromUnknown(nint unknown)
    {
        var hr = OleNative.QueryInterface(unknown, OleNative.IID_IDispatch, out var dispatch);
        if (hr < 0 || dispatch == 0)
            throw new ComCallException($"Object does not implement IDispatch (0x{hr:X8}).", hr);
        return new DispatchObject(dispatch);
    }

    /// <summary>Wrap a pointer whose reference is handed over.</summary>
    internal static DispatchObject Attach(nint dispatch) => new(dispatch);

    public object? Get(string name, params object?[] args) =>
        Invoke(name, (ushort)(DISPATCH_PROPERTYGET | DISPATCH_METHOD), args);

    public DispatchObject GetObject(string name, params object?[] args) =>
        Get(name, args) as DispatchObject
        ?? throw new ComCallException($"'{name}' returned no object.", 0);

    public void Set(string name, object? value) =>
        Invoke(name, DISPATCH_PROPERTYPUT, [value]);

    public object? Call(string name, params object?[] args) =>
        Invoke(name, DISPATCH_METHOD, args);

    public int GetInt(string name, params object?[] args) => Convert.ToInt32(Get(name, args));

    public string GetString(string name, params object?[] args) => Get(name, args) as string ?? string.Empty;

    public bool GetBool(string name, params object?[] args) => Get(name, args) is true;

    private int GetDispId(string name)
    {
        if (_dispIds.TryGetValue(name, out var cached))
            return cached;

        var vtbl = *(nint**)Pointer;
        var iidNull = Guid.Empty;
        int dispId;
        int hr;
        fixed (char* pName = name)
        {
            char* names = pName;
            hr = ((delegate* unmanaged<nint, Guid*, char**, uint, uint, int*, int>)vtbl[5])(
                _ptr, &iidNull, &names, 1, OleNative.LOCALE_USER_DEFAULT, &dispId);
        }
        if (hr < 0)
            throw new ComCallException($"Unknown member '{name}' (0x{hr:X8}).", hr);

        _dispIds[name] = dispId;
        return dispId;
    }

    private object? Invoke(string name, ushort flags, object?[] args)
    {
        var dispId = GetDispId(name);
        var count = args.Length;
        var vargs = count > 0
            ? (Variant*)NativeMemory.AllocZeroed((nuint)count, (nuint)sizeof(Variant))
            : null;

        try
        {
            // DISPPARAMS takes arguments in reverse order.
            for (var i = 0; i < count; i++)
                vargs[count - 1 - i] = VariantConverter.From(args[i]);

            var namedPut = DISPID_PROPERTYPUT;
            var dp = new DispParams
            {
                rgvarg = vargs,
                cArgs = (uint)count,
                rgdispidNamedArgs = flags == DISPATCH_PROPERTYPUT ? &namedPut : null,
                cNamedArgs = flags == DISPATCH_PROPERTYPUT ? 1u : 0u,
            };

            var result = default(Variant);
            var deadline = DateTime.UtcNow + BusyTimeout;
            var delay = 50;
            while (true)
            {
                var excep = default(ExcepInfo);
                uint argErr = 0;
                var iidNull = Guid.Empty;
                var vtbl = *(nint**)Pointer;
                var hr = ((delegate* unmanaged<nint, int, Guid*, uint, ushort, DispParams*, Variant*, ExcepInfo*, uint*, int>)vtbl[6])(
                    _ptr, dispId, &iidNull, OleNative.LOCALE_USER_DEFAULT, flags, &dp,
                    flags == DISPATCH_PROPERTYPUT ? null : &result, &excep, &argErr);

                if (hr >= 0)
                {
                    excep.Free();
                    try { return VariantConverter.ToObject(result); }
                    finally { OleNative.VariantClear(&result); }
                }

                if (hr is OleNative.RPC_E_CALL_REJECTED or OleNative.RPC_E_SERVERCALL_RETRYLATER)
                {
                    excep.Free();
                    if (DateTime.UtcNow > deadline)
                        throw new WordBusyException(name, hr);
                    Thread.Sleep(delay);
                    delay = Math.Min(delay * 2, 500);
                    continue;
                }

                var message = hr == OleNative.DISP_E_EXCEPTION ? excep.Description() : null;
                var scode = excep.scode;
                excep.Free();
                if (hr == OleNative.DISP_E_EXCEPTION && scode != 0)
                    hr = scode;
                throw new ComCallException(
                    string.IsNullOrWhiteSpace(message)
                        ? $"COM call '{name}' failed (0x{hr:X8})."
                        : $"COM call '{name}' failed: {message.Trim()}",
                    hr);
            }
        }
        finally
        {
            for (var i = 0; i < count; i++)
                OleNative.VariantClear(&vargs[i]);
            if (vargs != null)
                NativeMemory.Free(vargs);
        }
    }

    public void Dispose()
    {
        var p = _ptr;
        _ptr = 0;
        if (p != 0)
            OleNative.Release(p);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct DispParams
    {
        public Variant* rgvarg;
        public int* rgdispidNamedArgs;
        public uint cArgs;
        public uint cNamedArgs;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ExcepInfo
    {
        public ushort wCode;
        public ushort wReserved;
        public nint bstrSource;
        public nint bstrDescription;
        public nint bstrHelpFile;
        public uint dwHelpContext;
        public nint pvReserved;
        public nint pfnDeferredFillIn;
        public int scode;

        public readonly string? Description() =>
            bstrDescription == 0 ? null : Marshal.PtrToStringBSTR(bstrDescription);

        public void Free()
        {
            if (bstrSource != 0) Marshal.FreeBSTR(bstrSource);
            if (bstrDescription != 0) Marshal.FreeBSTR(bstrDescription);
            if (bstrHelpFile != 0) Marshal.FreeBSTR(bstrHelpFile);
            bstrSource = bstrDescription = bstrHelpFile = 0;
        }
    }
}

/// <summary>Releases every COM object tracked in it, in reverse order.</summary>
[SupportedOSPlatform("windows")]
public sealed class ComScope : IDisposable
{
    private readonly List<DispatchObject> _objects = [];

    public DispatchObject Track(DispatchObject obj)
    {
        _objects.Add(obj);
        return obj;
    }

    /// <summary>Get a child object and track it.</summary>
    public DispatchObject Get(DispatchObject parent, string name, params object?[] args) =>
        Track(parent.GetObject(name, args));

    public void Dispose()
    {
        for (var i = _objects.Count - 1; i >= 0; i--)
            _objects[i].Dispose();
        _objects.Clear();
    }
}
