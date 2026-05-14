using System;
using System.Text.RegularExpressions;
using RelaxToolsNext.Features.GrepSearch;
using Xunit;

namespace RelaxToolsNext.Tests.Features.GrepSearch;

public class GrepSearchCoreTests
{
    // ---- BuildRegex ----

    [Fact]
    public void BuildRegex_Literal_EscapesSpecialChars()
    {
        var opt = new GrepOptions("a.b", UseRegex: false, CaseSensitive: false, AllSheets: true, IncludeShapes: false);
        var rx = GrepSearchCore.BuildRegex(opt);

        Assert.Matches(rx, "a.b");
        Assert.DoesNotMatch(rx, "axb"); // `.` がリテラル扱いなので任意 1 文字には一致しない
    }

    [Fact]
    public void BuildRegex_Regex_PatternUsedAsIs()
    {
        var opt = new GrepOptions("a.b", UseRegex: true, CaseSensitive: true, AllSheets: true, IncludeShapes: false);
        var rx = GrepSearchCore.BuildRegex(opt);

        Assert.Matches(rx, "axb"); // `.` が任意 1 文字メタ
        Assert.DoesNotMatch(rx, "AXB"); // 大文字小文字区別
    }

    [Fact]
    public void BuildRegex_CaseInsensitive_MatchesAnyCase()
    {
        var opt = new GrepOptions("foo", UseRegex: false, CaseSensitive: false, AllSheets: true, IncludeShapes: false);
        var rx = GrepSearchCore.BuildRegex(opt);

        Assert.Matches(rx, "FOO");
        Assert.Matches(rx, "Foo");
    }

    [Fact]
    public void BuildRegex_EmptyKeyword_Throws()
    {
        var opt = new GrepOptions("", UseRegex: false, CaseSensitive: false, AllSheets: true, IncludeShapes: false);
        Assert.Throws<ArgumentException>(() => GrepSearchCore.BuildRegex(opt));
    }

    // ---- IsMatch ----

    [Fact]
    public void IsMatch_NullOrEmpty_ReturnsFalse()
    {
        var rx = new Regex("foo");
        Assert.False(GrepSearchCore.IsMatch(null, rx));
        Assert.False(GrepSearchCore.IsMatch("", rx));
    }

    [Fact]
    public void IsMatch_PatternFound_ReturnsTrue()
    {
        var rx = new Regex("foo");
        Assert.True(GrepSearchCore.IsMatch("foobar", rx));
    }
}
