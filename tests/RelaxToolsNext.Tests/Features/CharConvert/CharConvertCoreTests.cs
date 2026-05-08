using RelaxToolsNext.Features.CharConvert;

namespace RelaxToolsNext.Tests.Features.CharConvert;

public class CharConvertCoreTests
{
    [Theory]
    [InlineData("ＡＢＣ", "ABC")]
    [InlineData("ｱｲｳ", "ｱｲｳ")]            // 半角カナはそのまま (ASCII 範囲外)
    [InlineData("１２３", "123")]
    [InlineData("Ａ B　Ｃ", "A B C")]      // 全角スペースも半角に
    [InlineData("", "")]
    [InlineData("hello", "hello")]
    public void ToHalfWidthAscii_ConvertsFullWidthAsciiAndSpace(string input, string expected)
    {
        Assert.Equal(expected, CharConvertCore.ToHalfWidthAscii(input));
    }

    [Theory]
    [InlineData("ABC", "ＡＢＣ")]
    [InlineData("123", "１２３")]
    [InlineData("A B", "Ａ　Ｂ")]            // 半角スペース → 全角
    [InlineData("", "")]
    [InlineData("あいう", "あいう")]         // 日本語はそのまま
    public void ToFullWidthAscii_ConvertsHalfWidthAsciiAndSpace(string input, string expected)
    {
        Assert.Equal(expected, CharConvertCore.ToFullWidthAscii(input));
    }

    [Theory]
    [InlineData("Hello World", "HELLO WORLD")]
    [InlineData("MixedCASE", "MIXEDCASE")]
    [InlineData("", "")]
    public void ToUpperInvariant_Works(string input, string expected)
    {
        Assert.Equal(expected, CharConvertCore.ToUpperInvariant(input));
    }

    [Theory]
    [InlineData("Hello World", "hello world")]
    [InlineData("MIXEDcase", "mixedcase")]
    [InlineData("", "")]
    public void ToLowerInvariant_Works(string input, string expected)
    {
        Assert.Equal(expected, CharConvertCore.ToLowerInvariant(input));
    }

    [Fact]
    public void ToHiragana_ThrowsNotImplementedException_PerQ003()
    {
        var ex = Assert.Throws<NotImplementedException>(() => CharConvertCore.ToHiragana("カタカナ"));
        Assert.Contains("Q-003", ex.Message);
    }

    [Fact]
    public void ToKatakana_ThrowsNotImplementedException_PerQ003()
    {
        var ex = Assert.Throws<NotImplementedException>(() => CharConvertCore.ToKatakana("ひらがな"));
        Assert.Contains("Q-003", ex.Message);
    }

    [Fact]
    public void ToHalfWidthAscii_NullInput_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => CharConvertCore.ToHalfWidthAscii(null!));
    }

    [Fact]
    public void RoundTrip_FullToHalfToFull_PreservesAsciiOnlyText()
    {
        const string original = "Hello World 123";
        var fullWidth = CharConvertCore.ToFullWidthAscii(original);
        var roundTripped = CharConvertCore.ToHalfWidthAscii(fullWidth);
        Assert.Equal(original, roundTripped);
    }
}
