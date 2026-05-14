using System;
using RelaxToolsNext.Features.SheetDiff;
using Xunit;

namespace RelaxToolsNext.Tests.Features.SheetDiff;

public class SheetDiffCoreTests
{
    // ---- CompareValues: golden ----

    [Fact]
    public void CompareValues_Identical_NoDiff()
    {
        var a = new string?[,] { { "a", "b" }, { "c", "d" } };
        var b = new string?[,] { { "a", "b" }, { "c", "d" } };

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Empty(diffs);
    }

    [Fact]
    public void CompareValues_OneCellDifferent_OneDiff()
    {
        var a = new string?[,] { { "a", "b" }, { "c", "d" } };
        var b = new string?[,] { { "a", "X" }, { "c", "d" } };

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Single(diffs);
        Assert.Equal((0, 1), (diffs[0].Row, diffs[0].Col));
        Assert.Equal("b", diffs[0].ValueA);
        Assert.Equal("X", diffs[0].ValueB);
    }

    // ---- CompareValues: 主要エッジ ----

    [Fact]
    public void CompareValues_DifferentSize_HandlesOverhang()
    {
        var a = new string?[,] { { "a" } };
        var b = new string?[,] { { "a", "b" } };

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Single(diffs);
        Assert.Equal("", diffs[0].ValueA);
        Assert.Equal("b", diffs[0].ValueB);
    }

    [Fact]
    public void CompareValues_NullVsEmpty_TreatedAsEqual()
    {
        var a = new string?[,] { { null } };
        var b = new string?[,] { { "" } };

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Empty(diffs);
    }

    [Fact]
    public void CompareValues_BothEmpty_NoDiff()
    {
        var a = new string?[0, 0];
        var b = new string?[0, 0];

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Empty(diffs);
    }

    // ---- BuildHtmlReport ----

    [Fact]
    public void BuildHtmlReport_ContainsTitlesAndCounts()
    {
        var diffs = new[] { new DiffEntry(0, 0, "x", "y") };

        var html = SheetDiffCore.BuildHtmlReport("SheetA", "SheetB", diffs);

        Assert.Contains("SheetA", html);
        Assert.Contains("SheetB", html);
        Assert.Contains("差分件数: 1", html);
        Assert.Contains("R1C1", html);
    }

    [Fact]
    public void BuildHtmlReport_EscapesHtmlChars()
    {
        var diffs = new[] { new DiffEntry(0, 0, "<a>", "&b") };

        var html = SheetDiffCore.BuildHtmlReport("A", "B", diffs);

        Assert.Contains("&lt;a&gt;", html);
        Assert.Contains("&amp;b", html);
    }
}
