using System.Runtime.CompilerServices;
using DocxMcp.Word.Com;
using Xunit;

namespace DocxMcp.Tests.Word;

public class ComLayoutTests
{
    [Fact]
    public void Variant_has_the_64_bit_OLE_layout()
    {
        // VARIANT is 24 bytes on 64-bit Windows (x64 and arm64), value at offset 8.
        Assert.Equal(24, Unsafe.SizeOf<Variant>());
        var v = new Variant { llVal = 0x0102030405060708 };
        Assert.Equal(0x05060708, v.lVal);
        Assert.Equal(0, v.vt);
    }
}
