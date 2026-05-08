using RelaxToolsNext.Features.Hanko;

namespace RelaxToolsNext.Tests.Features.Hanko;

public class HankoCoreTests
{
    [Theory]
    [InlineData("山田", "山田")]
    [InlineData("田", "田")]                 // 1 文字
    [InlineData("やまだた", "やまだた")]       // 4 文字 (上限)
    [InlineData("YAMA", "YAMA")]              // ASCII 4 文字
    [InlineData("  山田  ", "山田")]          // 前後空白 trim
    public void ValidateName_AcceptsValidInputs(string input, string expected)
    {
        Assert.Equal(expected, HankoCore.ValidateName(input));
    }

    [Theory]
    [InlineData("やまだたろう")]   // 5 文字
    [InlineData("ABCDE")]            // 5 文字 ASCII
    [InlineData("やまだたかし郎")] // 7 文字
    public void ValidateName_RejectsTooLongInputs(string input)
    {
        var ex = Assert.Throws<ArgumentException>(() => HankoCore.ValidateName(input));
        Assert.Contains("4文字", ex.Message);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]                       // 空白のみ
    [InlineData("\t\n")]                      // 空白文字のみ
    public void ValidateName_RejectsEmptyOrWhitespace(string input)
    {
        var ex = Assert.Throws<ArgumentException>(() => HankoCore.ValidateName(input));
        Assert.Contains("空", ex.Message);
    }

    [Fact]
    public void ValidateName_NullInput_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => HankoCore.ValidateName(null));
    }

    [Fact]
    public void OneCentimeterInPoints_IsApproximately28_3()
    {
        // 1 inch = 72 pt, 1 inch = 2.54 cm → 1 cm ≒ 28.346 pt
        Assert.InRange(HankoCore.OneCentimeterInPoints, 28.3f, 28.4f);
    }

    [Fact]
    public void RedColorOle_HasRedComponentInLowByte()
    {
        // OLE color: 0x00BBGGRR、赤は B=00 G=00 R=FF → 0x000000FF
        Assert.Equal(0x000000FF, HankoCore.RedColorOle);
    }

    [Fact]
    public void MaxNameLength_IsFourPerQ004()
    {
        Assert.Equal(4, HankoCore.MaxNameLength);
    }
}
