using RelaxToolsNext.Features.CrossCursor;

namespace RelaxToolsNext.Tests.Features.CrossCursor;

public class CrossCursorCoreTests
{
    [Fact]
    public void RowHighlightFormula_IsExpectedExpression()
    {
        Assert.Equal("=ROW()=CELL(\"row\")", CrossCursorCore.RowHighlightFormula);
    }

    [Fact]
    public void ColumnHighlightFormula_IsExpectedExpression()
    {
        Assert.Equal("=COLUMN()=CELL(\"col\")", CrossCursorCore.ColumnHighlightFormula);
    }

    [Fact]
    public void HighlightColorOle_IsLightYellowBGR()
    {
        // OLE color は BGR 並び。#FFFFCC (RGB 薄黄) → BGR で 0xCCFFFF
        Assert.Equal(0xCCFFFF, CrossCursorCore.HighlightColorOle);
    }

    [Theory]
    [InlineData("=ROW()=CELL(\"row\")", true)]
    [InlineData("=COLUMN()=CELL(\"col\")", true)]
    [InlineData("=ROW()=CELL(\"ROW\")", true)]   // 大小文字非依存
    [InlineData("=A1>10", false)]                // 関係ない式
    [InlineData("", false)]
    [InlineData(null, false)]
    public void IsOurFormula_DetectsOwnFormulasIgnoringCase(string? formula, bool expected)
    {
        Assert.Equal(expected, CrossCursorCore.IsOurFormula(formula));
    }
}
