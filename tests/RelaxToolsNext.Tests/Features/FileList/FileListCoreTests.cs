using System;
using System.IO;
using System.Linq;
using RelaxToolsNext.Features.FileList;
using Xunit;

namespace RelaxToolsNext.Tests.Features.FileList;

public class FileListCoreTests
{
    // ---- NormalizeExtensions ----

    [Theory]
    [InlineData("xlsx,docx,pdf", new[] { ".xlsx", ".docx", ".pdf" })]
    [InlineData("*.xlsx;*.docx", new[] { ".xlsx", ".docx" })]
    [InlineData(".XLSX,.DOCX", new[] { ".xlsx", ".docx" })]   // 大小区別なし
    [InlineData("", new string[0])]
    [InlineData("   ", new string[0])]
    public void NormalizeExtensions_VariousFormats_Normalize(string input, string[] expected)
    {
        var result = FileListCore.NormalizeExtensions(input);
        Assert.Equal(expected, result);
    }

    [Fact]
    public void NormalizeExtensions_Duplicates_Deduplicated()
    {
        var result = FileListCore.NormalizeExtensions("xlsx,XLSX,xlsx");
        Assert.Single(result);
        Assert.Equal(".xlsx", result[0]);
    }

    [Fact]
    public void NormalizeExtensions_Null_ReturnsEmpty()
    {
        Assert.Empty(FileListCore.NormalizeExtensions(null));
    }

    // ---- Enumerate (実ファイルシステム使用、軽量検証のみ) ----

    [Fact]
    public void Enumerate_NoFilter_ReturnsAll()
    {
        var temp = Path.Combine(Path.GetTempPath(), "rtxnext_test_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            File.WriteAllText(Path.Combine(temp, "a.txt"), "x");
            File.WriteAllText(Path.Combine(temp, "b.csv"), "x");

            var entries = FileListCore.Enumerate(temp, recursive: false, Array.Empty<string>());

            Assert.Equal(2, entries.Count);
        }
        finally { Directory.Delete(temp, true); }
    }

    [Fact]
    public void Enumerate_WithFilter_OnlyMatching()
    {
        var temp = Path.Combine(Path.GetTempPath(), "rtxnext_test_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            File.WriteAllText(Path.Combine(temp, "a.txt"), "x");
            File.WriteAllText(Path.Combine(temp, "b.csv"), "x");
            File.WriteAllText(Path.Combine(temp, "c.csv"), "x");

            var entries = FileListCore.Enumerate(temp, recursive: false, new[] { ".csv" });

            Assert.Equal(2, entries.Count);
            Assert.All(entries, e => Assert.EndsWith(".csv", e.Name));
        }
        finally { Directory.Delete(temp, true); }
    }

    [Fact]
    public void Enumerate_MissingFolder_Throws()
    {
        Assert.Throws<DirectoryNotFoundException>(() =>
            FileListCore.Enumerate(@"X:\nonexistent_zzz_" + Guid.NewGuid(), false, Array.Empty<string>()));
    }
}
