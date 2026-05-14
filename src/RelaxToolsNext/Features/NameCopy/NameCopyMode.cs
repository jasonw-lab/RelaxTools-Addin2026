namespace RelaxToolsNext.Features.NameCopy;

/// <summary>
/// F1-02 名前コピーの 4 variants。
/// </summary>
public enum NameCopyMode
{
    /// <summary>ブック名のみ (例: Book1.xlsx)。</summary>
    BookName,

    /// <summary>ブックのフルパス。ローカルドライブ形式 (例: C:\folder\Book1.xlsx)。</summary>
    BookFullPath,

    /// <summary>ブックのフルパス。マップネットワークドライブは UNC に変換 (例: \\server\share\folder\Book1.xlsx)。</summary>
    BookFullPathUnc,

    /// <summary>ActiveWorkbook の全シート名を改行区切りで列挙。</summary>
    SheetList,
}
