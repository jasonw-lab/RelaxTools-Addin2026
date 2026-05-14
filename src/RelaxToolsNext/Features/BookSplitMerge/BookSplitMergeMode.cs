namespace RelaxToolsNext.Features.BookSplitMerge;

/// <summary>
/// F1-05 ブック分割マージのモード。
/// </summary>
public enum BookSplitMergeMode
{
    /// <summary>アクティブブックの全シートを 1 シート = 1 ブックで指定フォルダに保存。</summary>
    Split,

    /// <summary>選択フォルダ内の全 .xlsx を 1 ブックに統合 (シート名衝突は連番リネーム)。</summary>
    Merge,
}
