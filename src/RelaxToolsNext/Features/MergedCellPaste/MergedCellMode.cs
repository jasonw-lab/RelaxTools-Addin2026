namespace RelaxToolsNext.Features.MergedCellPaste;

/// <summary>
/// F1-01 結合セル安全コピペの 3 オペレーション。
/// </summary>
public enum MergedCellMode
{
    /// <summary>選択範囲を TSV としてクリップボードへ。結合セルはアンカー (左上) 値のみ書き出す。</summary>
    Copy,

    /// <summary>クリップボード TSV を選択範囲へ値ペースト。結合セルはアンカーのみに書き込み、非アンカーセルは無視。</summary>
    PasteValue,

    /// <summary>クリップボード TSV を選択範囲へ数式ペースト。アンカーのみに書き込み (文字列として "=foo" を数式扱い)。</summary>
    PasteFormula,
}
