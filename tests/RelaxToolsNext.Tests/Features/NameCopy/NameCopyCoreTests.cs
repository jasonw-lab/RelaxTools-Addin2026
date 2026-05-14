using System;
using RelaxToolsNext.Features.NameCopy;
using Xunit;

namespace RelaxToolsNext.Tests.Features.NameCopy;

public class NameCopyCoreTests
{
    // ---- FormatSheetList ----

    [Fact]
    public void FormatSheetList_JoinsWithCrlf_NoTrailingNewline()
    {
        var sheets = new[] { "Sheet1", "Sheet2", "Sheet3" };

        var result = NameCopyCore.FormatSheetList(sheets);

        Assert.Equal("Sheet1\r\nSheet2\r\nSheet3", result);
    }

    [Fact]
    public void FormatSheetList_SingleSheet_NoSeparator()
    {
        var sheets = new[] { "OnlyOne" };

        var result = NameCopyCore.FormatSheetList(sheets);

        Assert.Equal("OnlyOne", result);
    }

    [Fact]
    public void FormatSheetList_Empty_ReturnsEmpty()
    {
        var result = NameCopyCore.FormatSheetList(Array.Empty<string>());

        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void FormatSheetList_NullInput_Throws()
    {
        Assert.Throws<ArgumentNullException>(() => NameCopyCore.FormatSheetList(null!));
    }

    // ---- ToUncPath: golden path ----

    [Fact]
    public void ToUncPath_MappedDrive_ReplacesWithUncRoot()
    {
        // Z: が \\server\share にマップされている想定
        var result = NameCopyCore.ToUncPath(@"Z:\projects\Book1.xlsx",
            drive => drive == "Z" ? @"\\server\share" : null);

        Assert.Equal(@"\\server\share\projects\Book1.xlsx", result);
    }

    // ---- ToUncPath: 主要エッジ ----

    [Fact]
    public void ToUncPath_LocalDrive_ReturnsAsIs()
    {
        var result = NameCopyCore.ToUncPath(@"C:\Users\foo\Book1.xlsx",
            _ => null);

        Assert.Equal(@"C:\Users\foo\Book1.xlsx", result);
    }

    [Fact]
    public void ToUncPath_AlreadyUnc_ReturnsAsIs()
    {
        var input = @"\\server\share\folder\file.xlsx";
        var result = NameCopyCore.ToUncPath(input, _ => @"\\other\path");

        Assert.Equal(input, result);
    }

    [Theory]
    [InlineData("")]
    [InlineData("Book1.xlsx")]      // 未保存ブック名のみ
    [InlineData("relative/path")]    // 相対パス
    public void ToUncPath_NonDriveLetterFormat_ReturnsAsIs(string input)
    {
        var result = NameCopyCore.ToUncPath(input, _ => @"\\never\reached");

        Assert.Equal(input, result);
    }

    [Fact]
    public void ToUncPath_NullResolver_Throws()
    {
        Assert.Throws<ArgumentNullException>(() =>
            NameCopyCore.ToUncPath(@"Z:\file.xlsx", null!));
    }
}
