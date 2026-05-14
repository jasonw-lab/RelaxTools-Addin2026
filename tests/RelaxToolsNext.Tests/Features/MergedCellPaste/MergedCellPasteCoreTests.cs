using System;
using System.Linq;
using RelaxToolsNext.Features.MergedCellPaste;
using Xunit;

namespace RelaxToolsNext.Tests.Features.MergedCellPaste;

public class MergedCellPasteCoreTests
{
    // ---- Serialize: golden path ----

    [Fact]
    public void Serialize_AllAnchors_TabSeparated()
    {
        var values = new[,]
        {
            { "a", "b" },
            { "c", "d" },
        };
        var anchors = new[,]
        {
            { true, true },
            { true, true },
        };

        var result = MergedCellPasteCore.Serialize(values, anchors);

        Assert.Equal("a\tb\r\nc\td", result);
    }

    [Fact]
    public void Serialize_MergedNonAnchor_EmptyValue()
    {
        // 2x2 で右上が結合の非アンカー (左上 a の merge area の一部)
        var values = new[,]
        {
            { "a", "" },
            { "c", "d" },
        };
        var anchors = new[,]
        {
            { true,  false },  // 右上は非アンカー
            { true,  true },
        };

        var result = MergedCellPasteCore.Serialize(values, anchors);

        Assert.Equal("a\t\r\nc\td", result);
    }

    // ---- Serialize: 主要エッジ ----

    [Fact]
    public void Serialize_TabInValue_QuotesField()
    {
        var values = new[,] { { "a\tb" } };
        var anchors = new[,] { { true } };

        var result = MergedCellPasteCore.Serialize(values, anchors);

        Assert.Equal("\"a\tb\"", result);
    }

    [Fact]
    public void Serialize_DimensionMismatch_Throws()
    {
        var values = new[,] { { "a" } };
        var anchors = new[,] { { true, false } };

        Assert.Throws<ArgumentException>(() =>
            MergedCellPasteCore.Serialize(values, anchors));
    }

    // ---- Parse (TSV) ----

    [Fact]
    public void Parse_TabDelimited_Works()
    {
        var rows = MergedCellPasteCore.Parse("a\tb\r\nc\td");

        Assert.Equal(2, rows.Count);
        Assert.Equal(new[] { "a", "b" }, rows[0]);
        Assert.Equal(new[] { "c", "d" }, rows[1]);
    }

    // ---- WritableCells ----

    [Fact]
    public void WritableCells_ReturnsOnlyAnchors()
    {
        var anchors = new[,]
        {
            { true,  false },
            { false, true },
        };

        var result = MergedCellPasteCore.WritableCells(2, 2, anchors).ToList();

        Assert.Equal(2, result.Count);
        Assert.Contains((0, 0), result);
        Assert.Contains((1, 1), result);
    }

    [Fact]
    public void WritableCells_AllAnchors_ReturnsAll()
    {
        var anchors = new[,]
        {
            { true, true },
            { true, true },
        };

        var result = MergedCellPasteCore.WritableCells(2, 2, anchors).ToList();

        Assert.Equal(4, result.Count);
    }
}
