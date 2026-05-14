using System;
using System.Linq;
using RelaxToolsNext.Features.SheetDiff;
using Xunit;

namespace RelaxToolsNext.Tests.Features.SheetDiff;

public class SheetDiffCoreTests
{
    // ---- CompareValues (後方互換シム、A1 起点) ----

    [Fact]
    public void CompareValues_Identical_NoDiff()
    {
        var a = new string?[,] { { "a", "b" }, { "c", "d" } };
        var b = new string?[,] { { "a", "b" }, { "c", "d" } };

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Empty(diffs);
    }

    [Fact]
    public void CompareValues_OneCellDifferent_ReturnsAbsoluteCoords()
    {
        var a = new string?[,] { { "a", "b" }, { "c", "d" } };
        var b = new string?[,] { { "a", "X" }, { "c", "d" } };

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Single(diffs);
        // A1 起点なので 1-based (1, 2) が "b" / "X" 位置
        Assert.Equal((1, 2), (diffs[0].Row, diffs[0].Col));
        Assert.Equal("b", diffs[0].ValueA);
        Assert.Equal("X", diffs[0].ValueB);
    }

    [Fact]
    public void CompareValues_DifferentSize_HandlesOverhang()
    {
        var a = new string?[,] { { "a" } };
        var b = new string?[,] { { "a", "b" } };

        var diffs = SheetDiffCore.CompareValues(a, b);

        Assert.Single(diffs);
        Assert.Equal((1, 2), (diffs[0].Row, diffs[0].Col));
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

    // ---- CompareSheets: UsedRange の絶対座標を保持する (P1-001 修正) ----

    [Fact]
    public void CompareSheets_SameStartOffset_ReportsAbsoluteCoords()
    {
        // 両シートとも UsedRange が B2 (Row=2, Col=2) 起点で 2x2
        var a = new SheetRegion(2, 2, new string?[,] { { "a", "b" }, { "c", "d" } });
        var b = new SheetRegion(2, 2, new string?[,] { { "a", "X" }, { "c", "d" } });

        var diffs = SheetDiffCore.CompareSheets(a, b);

        Assert.Single(diffs);
        Assert.Equal((2, 3), (diffs[0].Row, diffs[0].Col)); // B2 起点で (0,1) は絶対 (2, 3)
        Assert.Equal("b", diffs[0].ValueA);
        Assert.Equal("X", diffs[0].ValueB);
    }

    [Fact]
    public void CompareSheets_DifferentStartOffsets_ComparesByAbsoluteCoords()
    {
        // A は B2 起点、B は C3 起点 — UsedRange の開始がずれている
        // 相対座標で比較すると「別セル同士を同じ位置として比較」してしまうケース
        var a = new SheetRegion(2, 2, new string?[,] { { "hello" } });   // 絶対 (2, 2) に "hello"
        var b = new SheetRegion(3, 3, new string?[,] { { "hello" } });   // 絶対 (3, 3) に "hello"

        var diffs = SheetDiffCore.CompareSheets(a, b);

        // 絶対座標で見ると (2,2) は A にのみ、(3,3) は B にのみ → 2 件差分
        Assert.Equal(2, diffs.Count);
        var pairs = diffs.Select(d => (d.Row, d.Col, d.ValueA, d.ValueB)).ToList();
        Assert.Contains((2, 2, "hello", ""), pairs);
        Assert.Contains((3, 3, "", "hello"), pairs);
    }

    [Fact]
    public void CompareSheets_OneRegionEmpty_AllOtherCellsAsDiff()
    {
        var a = new SheetRegion(1, 1, new string?[0, 0]);
        var b = new SheetRegion(2, 3, new string?[,] { { "x" } });

        var diffs = SheetDiffCore.CompareSheets(a, b);

        Assert.Single(diffs);
        Assert.Equal((2, 3), (diffs[0].Row, diffs[0].Col));
        Assert.Equal("", diffs[0].ValueA);
        Assert.Equal("x", diffs[0].ValueB);
    }

    [Fact]
    public void SheetRegion_InvalidStart_Throws()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new SheetRegion(0, 1, new string?[0, 0]));
        Assert.Throws<ArgumentOutOfRangeException>(() => new SheetRegion(1, 0, new string?[0, 0]));
    }

    // ---- BuildHtmlReport ----

    [Fact]
    public void BuildHtmlReport_AbsoluteCoordsInOutput()
    {
        var diffs = new[] { new DiffEntry(5, 3, "x", "y") };

        var html = SheetDiffCore.BuildHtmlReport("SheetA", "SheetB", diffs);

        Assert.Contains("SheetA", html);
        Assert.Contains("SheetB", html);
        Assert.Contains("差分件数: 1", html);
        Assert.Contains("R5C3", html); // 絶対座標 1-based がそのまま表示
    }

    [Fact]
    public void BuildHtmlReport_EscapesHtmlChars()
    {
        var diffs = new[] { new DiffEntry(1, 1, "<a>", "&b") };

        var html = SheetDiffCore.BuildHtmlReport("A", "B", diffs);

        Assert.Contains("&lt;a&gt;", html);
        Assert.Contains("&amp;b", html);
    }
}
