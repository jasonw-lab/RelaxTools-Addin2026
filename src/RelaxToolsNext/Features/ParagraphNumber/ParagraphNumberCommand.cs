using System;

namespace RelaxToolsNext.Features.ParagraphNumber;

/// <summary>
/// F-MVP-06: 選択範囲のセルに段落番号を付与する。
/// Phase 0 では Core ロジックのみ実装し、Excel への適用 (列のセルから階層を読み取り、結果を書き戻す)
/// は Day 3 以降に実装予定。
/// </summary>
public sealed class ParagraphNumberCommand
{
    public void Execute()
    {
        throw new NotImplementedException(
            "段落番号付与 (Phase 0 では Core ロジックのみ実装)。" +
            "Excel 適用部分の実装は F-MVP-06 完成 Day で実施。" +
            "テスト済 Core: ParagraphNumberCore.Generate(IReadOnlyList<int>)。");
    }
}
