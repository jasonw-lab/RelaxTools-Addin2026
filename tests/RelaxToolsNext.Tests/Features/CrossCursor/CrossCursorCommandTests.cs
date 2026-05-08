using RelaxToolsNext.Features.CrossCursor;

namespace RelaxToolsNext.Tests.Features.CrossCursor;

/// <summary>
/// F-MVP-04 十字カーソル Command のスケルトン契約検証 (L1)。
/// 本実装 (条件付き書式適用 / Excel COM 連携) は Phase 1 / Session 5 で着手 (Q-005)。
/// 内部に static フィールド <c>_enabled</c> がありテスト間で状態が共有されるため、
/// 各テストは toggle 偶数回で状態をニュートラルに保つ。
/// </summary>
public class CrossCursorCommandTests
{
    [Fact]
    public void Toggle_ThrowsNotImplementedExceptionWithDescriptiveMessage()
    {
        var cmd = new CrossCursorCommand();

        var ex1 = Assert.Throws<NotImplementedException>(() => cmd.Toggle());
        Assert.Contains("十字カーソル", ex1.Message);
        Assert.Contains("Q-005", ex1.Message);

        // 状態をニュートラルに戻すため再度 toggle (state 値は不問)
        Assert.Throws<NotImplementedException>(() => cmd.Toggle());
    }

    [Fact]
    public void Toggle_AlternatesOnOffMessageAcrossConsecutiveCalls()
    {
        var cmd = new CrossCursorCommand();

        var ex1 = Assert.Throws<NotImplementedException>(() => cmd.Toggle());
        var ex2 = Assert.Throws<NotImplementedException>(() => cmd.Toggle());

        // 2 回連続呼出しで「ON」と「OFF」のメッセージが入れ替わるべき (順序は不問)
        var first = ex1.Message.Contains("ON");
        var second = ex2.Message.Contains("ON");
        Assert.NotEqual(first, second);
    }
}
