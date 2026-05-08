using System;

namespace RelaxToolsNext.Features.Hanko;

/// <summary>
/// F-MVP-05: 認め印・職印の挿入。
/// Phase 0 ではスケルトン。Day 2 以降に Excel.Shapes.AddShape で円形シェイプ + 縦書きテキストを実装 (Q-004)。
/// </summary>
public sealed class HankoCommand
{
    public void Execute()
    {
        throw new NotImplementedException(
            "認め印挿入 (Phase 0 スケルトン)。" +
            "実装予定: 名前を InputBox で取得し、選択セル位置に直径 1cm の赤色縦書き円形シェイプを挿入 (Q-004)。");
    }
}
