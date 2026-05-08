using System;

namespace RelaxToolsNext.Features.CrossCursor;

/// <summary>
/// F-MVP-04: 十字カーソル（選択セルの行と列をハイライト）。
/// Phase 0 ではトグル状態管理のみ実装。条件付き書式の追加/削除は Day 2 以降で実装 (Q-005 で方式選定済)。
/// </summary>
public sealed class CrossCursorCommand
{
    private static bool _enabled;

    public void Toggle()
    {
        _enabled = !_enabled;
        throw new NotImplementedException(
            $"十字カーソル切替 (Phase 0 スケルトン)。次の状態: {(_enabled ? "ON" : "OFF")}。" +
            "条件付き書式による行列ハイライトの実装は F-MVP-04 着手時 (Q-005)。");
    }
}
