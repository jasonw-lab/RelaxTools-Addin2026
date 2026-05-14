using System;
using System.Text;
using RelaxToolsNext.Features.CsvRead;
using Xunit;

namespace RelaxToolsNext.Tests.Features.CsvRead;

public class CsvReadCoreTests
{
    public CsvReadCoreTests()
    {
        // .NET 8 では Shift-JIS (CP932) 利用前に CodePagesEncodingProvider 登録が必要
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    [Fact]
    public void DetectEncoding_Utf8Bom_ReturnsUtf8WithBom()
    {
        var bytes = new byte[] { 0xEF, 0xBB, 0xBF, 0x41 };
        var enc = CsvReadCore.DetectEncoding(bytes);

        Assert.Equal(Encoding.UTF8.CodePage, enc.CodePage);
    }

    [Fact]
    public void DetectEncoding_Utf16Le_ReturnsUtf16()
    {
        var bytes = new byte[] { 0xFF, 0xFE, 0x41, 0x00 };
        var enc = CsvReadCore.DetectEncoding(bytes);

        Assert.Equal(Encoding.Unicode.CodePage, enc.CodePage);
    }

    [Fact]
    public void DetectEncoding_PureAscii_ReturnsUtf8()
    {
        var bytes = Encoding.ASCII.GetBytes("hello,world");
        var enc = CsvReadCore.DetectEncoding(bytes);

        // ASCII は UTF-8 として妥当なので UTF-8 が返る
        Assert.Equal(Encoding.UTF8.CodePage, enc.CodePage);
    }

    [Fact]
    public void DetectEncoding_ShiftJis_FallsBackToCp932()
    {
        // "あ" の Shift-JIS バイト列 (0x82, 0xA0) — UTF-8 としては不正
        var bytes = new byte[] { 0x82, 0xA0 };
        var enc = CsvReadCore.DetectEncoding(bytes);

        Assert.Equal(932, enc.CodePage);
    }

    [Fact]
    public void Decode_StripsBom()
    {
        var bytes = new byte[] { 0xEF, 0xBB, 0xBF, 0x41, 0x42 };
        var text = CsvReadCore.Decode(bytes, Encoding.UTF8);

        Assert.Equal("AB", text);
    }

    [Fact]
    public void Decode_NullBytes_Throws()
    {
        Assert.Throws<ArgumentNullException>(() => CsvReadCore.Decode(null!, Encoding.UTF8));
    }
}
