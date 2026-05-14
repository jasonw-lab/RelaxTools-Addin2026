namespace RelaxToolsNext.Features.RowOps;

/// <summary>
/// F1-07 行操作の 4 種類。
/// </summary>
public enum RowOpsMode
{
    /// <summary>選択行の上に同数の空行を挿入。</summary>
    Insert,

    /// <summary>選択行を 1 回複製して直下に挿入。</summary>
    Duplicate,

    /// <summary>選択行を N 回複製して直下に挿入 (N はダイアログで指定)。</summary>
    DuplicateN,

    /// <summary>選択行を削除。</summary>
    Delete,
}
