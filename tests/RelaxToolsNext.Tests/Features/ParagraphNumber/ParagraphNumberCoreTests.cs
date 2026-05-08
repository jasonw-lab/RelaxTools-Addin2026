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
}
