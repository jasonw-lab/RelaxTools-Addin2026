using System;
using System.Collections.Generic;
using RelaxToolsNext.Features.BookSplitMerge;
using Xunit;

namespace RelaxToolsNext.Tests.Features.BookSplitMerge;

public class BookSplitMergeCoreTests
{
    // ---- SanitizeSheetName ----

    [Theory]
    [InlineData("Sheet1", "Sheet1")]
    [InlineData("a/b\\c?d*e[f]g:h", "a_b_c_d_e_f_g_h")]
    public void SanitizeSheetName_Replaces_InvalidChars(string input, string expected)
    {
        Assert.Equal(expected, BookSplitMergeCore.SanitizeSheetName(input));
    }

    [Fact]
    public void SanitizeSheetName_TooLong_Truncated()
    {
        var name = new string('x', 50);
        var result = BookSplitMergeCore.SanitizeSheetName(name);
        Assert.Equal(31, result.Length);
    }

    [Fact]
    public void SanitizeSheetName_Empty_DefaultsToSheet()
    {
        Assert.Equal("Sheet", BookSplitMergeCore.SanitizeSheetName(""));
    }

    // ---- MakeUniqueSheetName ----

    [Fact]
    public void MakeUniqueSheetName_NoConflict_ReturnsSanitized()
    {
        var existing = new List<string> { "Other" };
        Assert.Equal("Foo", BookSplitMergeCore.MakeUniqueSheetName("Foo", existing));
    }

    [Fact]
    public void MakeUniqueSheetName_Conflict_AppendsCounter()
    {
        var existing = new List<string> { "Foo", "Foo_2" };
        Assert.Equal("Foo_3", BookSplitMergeCore.MakeUniqueSheetName("Foo", existing));
    }

    [Fact]
    public void MakeUniqueSheetName_CaseInsensitiveConflict()
    {
        var existing = new List<string> { "foo" };
        Assert.Equal("Foo_2", BookSplitMergeCore.MakeUniqueSheetName("Foo", existing));
    }
}
