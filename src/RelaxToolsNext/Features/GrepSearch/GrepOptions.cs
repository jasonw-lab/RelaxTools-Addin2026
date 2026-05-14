namespace RelaxToolsNext.Features.GrepSearch;

/// <summary>
/// F1-03 拡張検索のオプション。
/// </summary>
public sealed record GrepOptions(
    string Keyword,
    bool UseRegex,
    bool CaseSensitive,
    bool AllSheets,
    bool IncludeShapes);
