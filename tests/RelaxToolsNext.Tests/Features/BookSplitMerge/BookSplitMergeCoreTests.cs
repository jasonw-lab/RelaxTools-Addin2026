using System;
using System.Collections.Generic;
using System.IO;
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

    // ---- MakeUniqueFilePath (P1-002 修正) ----

    [Fact]
    public void MakeUniqueFilePath_NoConflict_ReturnsBase()
    {
        var temp = Path.Combine(Path.GetTempPath(), "rtxnext_split_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var result = BookSplitMergeCore.MakeUniqueFilePath(temp, "Sheet1", ".xlsx", taken);

            Assert.Equal(Path.Combine(temp, "Sheet1.xlsx"), result);
            Assert.Contains("Sheet1.xlsx", taken);
        }
        finally { Directory.Delete(temp, true); }
    }

    [Fact]
    public void MakeUniqueFilePath_ConflictsWithExistingFile_AppendsCounter()
    {
        var temp = Path.Combine(Path.GetTempPath(), "rtxnext_split_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            File.WriteAllText(Path.Combine(temp, "Sheet1.xlsx"), "");
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var result = BookSplitMergeCore.MakeUniqueFilePath(temp, "Sheet1", ".xlsx", taken);

            Assert.Equal(Path.Combine(temp, "Sheet1_2.xlsx"), result);
        }
        finally { Directory.Delete(temp, true); }
    }

    [Fact]
    public void MakeUniqueFilePath_ConflictsWithSameRun_AppendsCounter()
    {
        var temp = Path.Combine(Path.GetTempPath(), "rtxnext_split_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var first = BookSplitMergeCore.MakeUniqueFilePath(temp, "Sheet1", ".xlsx", taken);
            var second = BookSplitMergeCore.MakeUniqueFilePath(temp, "Sheet1", ".xlsx", taken);
            var third = BookSplitMergeCore.MakeUniqueFilePath(temp, "Sheet1", ".xlsx", taken);

            Assert.Equal(Path.Combine(temp, "Sheet1.xlsx"), first);
            Assert.Equal(Path.Combine(temp, "Sheet1_2.xlsx"), second);
            Assert.Equal(Path.Combine(temp, "Sheet1_3.xlsx"), third);
        }
        finally { Directory.Delete(temp, true); }
    }

    [Fact]
    public void MakeUniqueFilePath_CaseInsensitive_OnWindows()
    {
        var temp = Path.Combine(Path.GetTempPath(), "rtxnext_split_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            File.WriteAllText(Path.Combine(temp, "sheet1.xlsx"), "");
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var result = BookSplitMergeCore.MakeUniqueFilePath(temp, "Sheet1", ".xlsx", taken);

            // 既存の sheet1.xlsx (小文字) と大小区別なく衝突判定
            Assert.Equal(Path.Combine(temp, "Sheet1_2.xlsx"), result);
        }
        finally { Directory.Delete(temp, true); }
    }

    [Fact]
    public void MakeUniqueFilePath_ExtensionWithoutDot_Normalized()
    {
        var temp = Path.Combine(Path.GetTempPath(), "rtxnext_split_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var result = BookSplitMergeCore.MakeUniqueFilePath(temp, "Sheet1", "xlsx", taken);

            Assert.EndsWith(".xlsx", result);
        }
        finally { Directory.Delete(temp, true); }
    }
}
