using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace DocxMcp.Word.Com;

/// <summary>
/// OLE VARIANT, 64-bit layout (24 bytes). Only the 64-bit Windows targets
/// (win-x64, win-arm64) are supported.
/// </summary>
[StructLayout(LayoutKind.Explicit, Size = 24)]
internal struct Variant
{
    public const ushort VT_EMPTY = 0;
    public const ushort VT_NULL = 1;
    public const ushort VT_I2 = 2;
    public const ushort VT_I4 = 3;
    public const ushort VT_R4 = 4;
    public const ushort VT_R8 = 5;
    public const ushort VT_CY = 6;
    public const ushort VT_DATE = 7;
    public const ushort VT_BSTR = 8;
    public const ushort VT_DISPATCH = 9;
    public const ushort VT_ERROR = 10;
    public const ushort VT_BOOL = 11;
    public const ushort VT_UNKNOWN = 13;
    public const ushort VT_I1 = 16;
    public const ushort VT_UI1 = 17;
    public const ushort VT_UI2 = 18;
    public const ushort VT_UI4 = 19;
    public const ushort VT_I8 = 20;
    public const ushort VT_UI8 = 21;
    public const ushort VT_INT = 22;
    public const ushort VT_UINT = 23;

    [FieldOffset(0)] public ushort vt;
    [FieldOffset(8)] public long llVal;
    [FieldOffset(8)] public int lVal;
    [FieldOffset(8)] public short iVal;
    [FieldOffset(8)] public byte bVal;
    [FieldOffset(8)] public double dblVal;
    [FieldOffset(8)] public float fltVal;
    [FieldOffset(8)] public nint ptr;
}

/// <summary>Marker for an omitted optional COM argument (VT_ERROR / DISP_E_PARAMNOTFOUND).</summary>
public sealed class ComMissing
{
    public static readonly ComMissing Value = new();
    private ComMissing() { }
}

[SupportedOSPlatform("windows")]
internal static class VariantConverter
{
    /// <summary>Build a VARIANT owning its resources (free with VariantClear).</summary>
    public static Variant From(object? value)
    {
        var v = default(Variant);
        switch (value)
        {
            case null:
                v.vt = Variant.VT_EMPTY;
                break;
            case ComMissing:
                v.vt = Variant.VT_ERROR;
                v.lVal = OleNative.DISP_E_PARAMNOTFOUND;
                break;
            case string s:
                v.vt = Variant.VT_BSTR;
                v.ptr = Marshal.StringToBSTR(s);
                break;
            case bool b:
                v.vt = Variant.VT_BOOL;
                v.iVal = b ? (short)-1 : (short)0;
                break;
            case int i:
                v.vt = Variant.VT_I4;
                v.lVal = i;
                break;
            case short sh:
                v.vt = Variant.VT_I2;
                v.iVal = sh;
                break;
            case long l:
                v.vt = Variant.VT_I8;
                v.llVal = l;
                break;
            case float f:
                v.vt = Variant.VT_R4;
                v.fltVal = f;
                break;
            case double d:
                v.vt = Variant.VT_R8;
                v.dblVal = d;
                break;
            case DispatchObject o:
                v.vt = Variant.VT_DISPATCH;
                v.ptr = o.Pointer;
                OleNative.AddRef(o.Pointer); // owned by the VARIANT, released by VariantClear
                break;
            default:
                throw new ArgumentException($"Unsupported COM argument type: {value.GetType().Name}");
        }
        return v;
    }

    /// <summary>
    /// Convert a VARIANT to a managed value. Interfaces get their own reference
    /// (the caller still clears the VARIANT).
    /// </summary>
    public static object? ToObject(in Variant v)
    {
        switch (v.vt)
        {
            case Variant.VT_EMPTY:
            case Variant.VT_NULL:
                return null;
            case Variant.VT_I2: return (int)v.iVal;
            case Variant.VT_I4:
            case Variant.VT_INT: return v.lVal;
            case Variant.VT_UI4:
            case Variant.VT_UINT: return (long)(uint)v.lVal;
            case Variant.VT_I1: return (int)(sbyte)v.bVal;
            case Variant.VT_UI1: return (int)v.bVal;
            case Variant.VT_UI2: return (int)(ushort)v.iVal;
            case Variant.VT_I8:
            case Variant.VT_UI8: return v.llVal;
            case Variant.VT_R4: return (double)v.fltVal;
            case Variant.VT_R8:
            case Variant.VT_DATE: return v.dblVal;
            case Variant.VT_BOOL: return v.iVal != 0;
            case Variant.VT_ERROR: return null;
            case Variant.VT_BSTR: return v.ptr == 0 ? string.Empty : Marshal.PtrToStringBSTR(v.ptr);
            case Variant.VT_DISPATCH:
            case Variant.VT_UNKNOWN:
                if (v.ptr == 0) return null;
                return DispatchObject.FromUnknown(v.ptr);
            default:
                throw new NotSupportedException($"Unsupported VARIANT type {v.vt}.");
        }
    }
}
