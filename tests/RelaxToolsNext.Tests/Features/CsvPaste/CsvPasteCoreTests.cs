using System;
using RelaxToolsNext.Features.CsvPaste;
using Xunit;

namespace RelaxToolsNext.Tests.Features.CsvPaste;

public class CsvPasteCoreTests
{
    // ---- DetectDelimiter ----

    [Theory]
    [InlineData("a\tb\tc", '\t')]      // タブを 1 つでも含めばタブ
    [InlineData("a,b,c", ',')]          // タブ無しならカンマ
    [InlineData("a,b\tc", '\t')]       // タブ優先
    [InlineData("singleline", ',')]     // 区切り無しはカンマ既定
    [InlineData("first\trow\nsecond,row", '\t')] // 1 行目のみ見る
    public void DetectDelimiter_FollowsFirstLine(string text, char expected)
    {
        Assert.Equal(expected, CsvPasteCore.DetectDelimiter(text));
    }

    // ---- Parse: golden path ----

    [Fact]
    public void Parse_SimpleCommaCsv_Returns2DArray()
    {
        var rows = CsvPasteCore.Parse("a,b,c\nd,e,f");

        Assert.Equal(2, rows.Count);
        Assert.Equal(new[] { "a", "b", "c" }, rows[0]);
        Assert.Equal(new[] { "d", "e", "f" }, rows[1]);
    }

    [Fact]
    public void Parse_TabDelimited_DetectsAndParses()
    {
        var rows = CsvPasteCore.Parse("a\tb\nc\td");

        Assert.Equal(2, rows.Count);
        Assert.Equal(new[] { "a", "b" }, rows[0]);
        Assert.Equal(new[] { "c", "d" }, rows[1]);
    }

    // ---- Parse: 主要エッジ ----

    [Fact]
    public void Parse_QuotedFieldWithComma_KeepsCommaInside()
    {
        var rows = CsvPasteCore.Parse("\"a,b\",c");

        Assert.Single(rows);
        Assert.Equal(new[] { "a,b", "c" }, rows[0]);
    }

    [Fact]
    public void Parse_EscapedQuotes_DoubledToSingle()
    {
        var rows = CsvPasteCore.Parse("\"He said \"\"hi\"\"\",rest");

        Assert.Single(rows);
        Assert.Equal(new[] { "He said \"hi\"", "rest" }, rows[0]);
    }

    [Fact]
    public void Parse_QuotedNewline_PreservedAsSingleField()
    {
        var rows = CsvPasteCore.Parse("\"line1\nline2\",b");

        Assert.Single(rows);
        Assert.Equal(new[] { "line1\nline2", "b" }, rows[0]);
    }

    [Fact]
    public void Parse_CrlfLineEndings_Handled()
    {
        var rows = CsvPasteCore.Parse("a,b\r\nc,d\r\n");

        Assert.Equal(2, rows.Count);
        Assert.Equal(new[] { "a", "b" }, rows[0]);
        Assert.Equal(new[] { "c", "d" }, rows[1]);
    }

    [Fact]
    public void Parse_Empty_ReturnsEmpty()
    {
        var rows = CsvPasteCore.Parse(string.Empty);

        Assert.Empty(rows);
    }

    [Fact]
    public void Parse_NullText_Throws()
    {
        Assert.Throws<ArgumentNullException>(() => CsvPasteCore.Parse(null!));
    }
}
