using RelaxToolsNext.Features.Hanko;

namespace RelaxToolsNext.Tests.Features.Hanko;

/// <summary>
/// F-MVP-05 認め印 Command のスケルトン契約検証 (L1)。
/// 本実装 (Shapes.AddShape + InputBox + 縦書きテキスト) は Phase 1 / Session 6 で着手 (Q-004)。
/// </summary>
public class HankoCommandTests
{
    [Fact]
    public void Execute_ThrowsNotImplementedExceptionReferencingQ004()
    {
        var cmd = new HankoCommand();
        var ex = Assert.Throws<NotImplementedException>(() => cmd.Execute());

        Assert.Contains("認め印", ex.Message);
        Assert.Contains("Q-004", ex.Message);
        Assert.Contains("Phase 0 スケルトン", ex.Message);
    }
}
