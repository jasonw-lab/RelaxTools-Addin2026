using RelaxToolsNext.Features.ParagraphNumber;

namespace RelaxToolsNext.Tests.Features.ParagraphNumber;

public class ParagraphNumberCoreTests
{
    [Fact]
    public void Generate_FlatLevel1_NumbersSequentially()
    {
        var result = ParagraphNumberCore.Generate(new[] { 1, 1, 1 });
        Assert.Equal(new[] { "1", "2", "3" }, result);
    }

    [Fact]
    public void Generate_NestedLevels_ProducesDottedNumbers()
    {
        var result = ParagraphNumberCore.Generate(new[] { 1, 2, 2, 1, 2 });
        Assert.Equal(new[] { "1", "1.1", "1.2", "2", "2.1" }, result);
    }

    [Fact]
    public void Generate_DeepHierarchy_BuildsCorrectly()
    {
        var result = ParagraphNumberCore.Generate(new[] { 1, 2, 3, 3, 2, 1 });
        Assert.Equal(new[] { "1", "1.1", "1.1.1", "1.1.2", "1.2", "2" }, result);
    }

    [Fact]
    public void Generate_GoingBackToShallow_ResetsDeeperCounters()
    {
        // 1 → 1.1 → 1.1.1 → 2 → 2.1 (深いカウンタはリセット)
        var result = ParagraphNumberCore.Generate(new[] { 1, 2, 3, 1, 2 });
        Assert.Equal(new[] { "1", "1.1", "1.1.1", "2", "2.1" }, result);
    }

    [Fact]
    public void Generate_StartingAtDeepLevel_FillsParentsWithZero()
    {
        // 仕様: 親階層がカウンタ未確立の状態で深い階層から始まると、親は 0 で埋める
        var result = ParagraphNumberCore.Generate(new[] { 3 });
        Assert.Single(result);
        Assert.Equal("0.0.1", result[0]);
    }

    [Fact]
    public void Generate_EmptyInput_ReturnsEmptyList()
    {
        var result = ParagraphNumberCore.Generate(Array.Empty<int>());
        Assert.Empty(result);
    }

    [Fact]
    public void Generate_NullInput_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => ParagraphNumberCore.Generate(null!));
    }

    [Fact]
    public void Generate_LevelZero_ThrowsArgumentException()
    {
        Assert.Throws<ArgumentException>(() => ParagraphNumberCore.Generate(new[] { 1, 0, 1 }));
    }

    [Fact]
    public void Generate_NegativeLevel_ThrowsArgumentException()
    {
        Assert.Throws<ArgumentException>(() => ParagraphNumberCore.Generate(new[] { -1 }));
    }

    // ============== StripExistingNumber (Q-013 解決後の Excel 適用部 idempotent 化) ==============

    [Theory]
    [InlineData("1 Heading", "Heading")]
    [InlineData("1.2 Sub heading", "Sub heading")]
    [InlineData("1.2.3 Deep", "Deep")]
    [InlineData("12.345 Many digits", "Many digits")]
    [InlineData("Heading", "Heading")]                  // 番号無し
    [InlineData("", "")]
    [InlineData("1", "")]                                // 番号のみ
    [InlineData("1.2", "")]
    [InlineData("1   spaces", "spaces")]                 // 複数スペース
    [InlineData(" 1 leading space", " 1 leading space")]// 先頭スペースは保護 (^は文頭)
    public void StripExistingNumber_HandlesVariousPrefixes(string input, string expected)
    {
        Assert.Equal(expected, ParagraphNumberCore.StripExistingNumber(input));
    }

    [Fact]
    public void StripExistingNumber_NullInput_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => ParagraphNumberCore.StripExistingNumber(null!));
    }

    // ============== FormatRow (番号 + 残テキスト の結合) ==============

    [Theory]
    [InlineData("1", "Heading", "1 Heading")]
    [InlineData("1.1", "Sub", "1.1 Sub")]
    [InlineData("2", "1 Old text", "2 Old text")]       // 既存番号差し替え
    [InlineData("3", "", "3")]                            // 空テキスト → 番号のみ
    [InlineData("3", "1.2.3", "3")]                      // 番号のみ → 番号のみ
    public void FormatRow_CombinesNumberAndStrippedText(string number, string text, string expected)
    {
        Assert.Equal(expected, ParagraphNumberCore.FormatRow(number, text));
    }

    [Fact]
    public void FormatRow_Idempotent_ReExecutionGivesSameResult()
    {
        // 1 回目: "Heading" → "1 Heading"
        var first = ParagraphNumberCore.FormatRow("1", "Heading");
        // 2 回目: "1 Heading" → "1 Heading" (idempotent)
        var second = ParagraphNumberCore.FormatRow("1", first);
        Assert.Equal(first, second);
    }

    [Fact]
    public void FormatRow_DifferentLevel_StripsAndReNumbers()
    {
        var first = ParagraphNumberCore.FormatRow("1", "Heading");
        var deeper = ParagraphNumberCore.FormatRow("1.1", first);
        Assert.Equal("1.1 Heading", deeper);
    }

    [Fact]
    public void FormatRow_NullNumber_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => ParagraphNumberCore.FormatRow(null!, "text"));
    }

    [Fact]
    public void FormatRow_NullText_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => ParagraphNumberCore.FormatRow("1", null!));
    }
}
