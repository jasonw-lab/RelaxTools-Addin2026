using RelaxToolsNext.Features.ParagraphNumber;

namespace RelaxToolsNext.Tests.Features.ParagraphNumber;

/// <summary>
/// F-MVP-06 段落番号 Command のスケルトン契約検証 (L1)。
/// Core ロジック (<see cref="ParagraphNumberCore.Generate"/>) は Day 2 で実装済 + テスト 9 件緑。
/// Excel 適用部 (選択列の階層判定 + 結果書き戻し) は Phase 1 / Session 7 で着手。
/// </summary>
public class ParagraphNumberCommandTests
{
    [Fact]
    public void Execute_ThrowsNotImplementedExceptionPointingToCoreApi()
    {
        var cmd = new ParagraphNumberCommand();
        var ex = Assert.Throws<NotImplementedException>(() => cmd.Execute());

        Assert.Contains("段落番号", ex.Message);
        Assert.Contains("ParagraphNumberCore.Generate", ex.Message);
        Assert.Contains("Phase 0", ex.Message);
    }
}
