namespace RelaxToolsNext.Features.Markdown;

/// <summary>
/// F1-10 Markdown 変換の方向。
/// </summary>
public enum MarkdownMode
{
    /// <summary>Excel 範囲 → Markdown テーブル (クリップボード)。</summary>
    ExcelToMarkdown,

    /// <summary>クリップボードの Markdown テーブル → Excel 範囲展開。</summary>
    MarkdownToExcel,
}
