using System.Collections.Generic;

namespace RelaxToolsNext.Features.CrossCursor;

/// <summary>
/// 十字カーソルの ON/OFF 状態をブック単位で保持する。
/// Phase 0 では <see cref="CrossCursorCommand"/> 内で static 単一インスタンスとして使用。
/// Phase 1 で DI 注入に切替え予定 (Q-T02 と統合)。
/// </summary>
public sealed class CrossCursorState
{
    private readonly Dictionary<string, bool> _byWorkbook = new();

    /// <summary>指定ブックの現在の有効状態を返す。未登録なら false。</summary>
    public bool IsEnabled(string workbookKey)
        => _byWorkbook.TryGetValue(workbookKey, out var v) && v;

    /// <summary>
    /// 指定ブックの状態を反転し、反転後の値を返す。
    /// </summary>
    public bool Toggle(string workbookKey)
    {
        var next = !IsEnabled(workbookKey);
        _byWorkbook[workbookKey] = next;
        return next;
    }
}
