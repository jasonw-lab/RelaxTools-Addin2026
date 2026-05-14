using System;
using RelaxToolsNext.Features.Markdown;
using Xunit;

namespace RelaxToolsNext.Tests.Features.Markdown;

public class MarkdownCoreTests
{
    // ---- Serialize ----

    [Fact]
    public void Serialize_2x2_HeaderAndDataRows()
    {
        var values = new[,]
        {
            { "h1", "h2" },
            { "v1", "v2" },
        };
        var md = MarkdownCore.Serialize(values);

        Assert.Equal("| h1 | h2 |\n| --- | --- |\n| v1 | v2 |\n", md);
    }

    [Fact]
    public void Serialize_NewlineInCell_ConvertedToBr()
    {
        var values = new[,] { { "line1\nline2" }, { "data" } };
        var md = MarkdownCore.Serialize(values);

        Assert.Contains("line1<br>line2", md);
    }

    [Fact]
    public void Serialize_PipeInCell_Escaped()
    {
        var values = new[,] { { "a|b" }, { "c" } };
        var md = MarkdownCore.Serialize(values);

        Assert.Contains(@"a\|b", md);
    }

    // ---- Parse ----

    [Fact]
    public void Parse_BasicTable_ReturnsHeaderAndRows()
    {
        var md = "| h1 | h2 |\n| --- | --- |\n| v1 | v2 |\n";
        var rows = MarkdownCore.Parse(md);

        Assert.Equal(2, rows.Count);
        Assert.Equal(new[] { "h1", "h2" }, rows[0]);
        Assert.Equal(new[] { "v1", "v2" }, rows[1]);
    }

    [Fact]
    public void Parse_AlignmentSeparator_Stripped()
    {
        var md = "| h |\n| :---: |\n| x |\n";
        var rows = MarkdownCore.Parse(md);

        Assert.Equal(2, rows.Count); // header + 1 row
    }

    [Fact]
    public void Parse_BrTag_UnescapedToNewline()
    {
        var md = "| h |\n| --- |\n| a<br>b |\n";
        var rows = MarkdownCore.Parse(md);

        Assert.Equal("a\nb", rows[1][0]);
    }

    [Fact]
    public void Parse_Empty_ReturnsEmpty()
    {
        Assert.Empty(MarkdownCore.Parse(""));
    }
}
