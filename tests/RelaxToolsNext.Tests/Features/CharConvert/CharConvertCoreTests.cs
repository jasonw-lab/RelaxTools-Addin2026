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

    // ============== Hiragana / Katakana (Q-003 解決) ==============

    [Theory]
    [InlineData("カタカナ", "かたかな")]
    [InlineData("アイウエオ", "あいうえお")]
    [InlineData("ァィゥェォ", "ぁぃぅぇぉ")]      // 小書きカナ
    [InlineData("ヴ", "ゔ")]                       // U+30F4 → U+3094
    [InlineData("ヶ", "ゖ")]                       // 範囲端 U+30F6 → U+3096
    [InlineData("ABC カタカナ 123", "ABC かたかな 123")]  // 混在: 英数はそのまま
    [InlineData("", "")]
    [InlineData("あいう", "あいう")]                // 既にひらがな → そのまま
    public void ToHiragana_ConvertsKatakanaOnly(string input, string expected)
    {
        Assert.Equal(expected, CharConvertCore.ToHiragana(input));
    }

    [Theory]
    [InlineData("ひらがな", "ヒラガナ")]
    [InlineData("あいうえお", "アイウエオ")]
    [InlineData("ぁぃぅぇぉ", "ァィゥェォ")]
    [InlineData("ゔ", "ヴ")]                       // U+3094 → U+30F4
    [InlineData("ゖ", "ヶ")]                       // 範囲端 U+3096 → U+30F6
    [InlineData("Hello ひらがな 99", "Hello ヒラガナ 99")]  // 混在
    [InlineData("", "")]
    [InlineData("カタカナ", "カタカナ")]            // 既にカタカナ → そのまま
    public void ToKatakana_ConvertsHiraganaOnly(string input, string expected)
    {
        Assert.Equal(expected, CharConvertCore.ToKatakana(input));
    }

    [Fact]
    public void ToHiragana_HalfWidthKatakana_NotConverted()
    {
        // 半角カナは Phase 0 では対象外 (Q-012 候補、Phase 1 検討)
        Assert.Equal("ｱｲｳ", CharConvertCore.ToHiragana("ｱｲｳ"));
    }

    [Fact]
    public void ToHiragana_NullInput_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => CharConvertCore.ToHiragana(null!));
    }

    [Fact]
    public void ToKatakana_NullInput_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => CharConvertCore.ToKatakana(null!));
    }

    [Fact]
    public void HiraganaKatakana_RoundTrip_PreservesText()
    {
        const string original = "あいうえおゔゖ";
        var katakana = CharConvertCore.ToKatakana(original);
        var roundTripped = CharConvertCore.ToHiragana(katakana);
        Assert.Equal(original, roundTripped);
    }

    // ============== 既存テスト (null / round-trip) ==============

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
