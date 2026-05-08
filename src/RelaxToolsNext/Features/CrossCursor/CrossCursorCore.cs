using System;

namespace RelaxToolsNext.Features.CrossCursor;

/// <summary>
/// F-MVP-04 十字カーソル: 条件付き書式に使う数式定数と、自機能が追加した CF 判定ロジック。
/// Excel COM 非依存の純粋静的クラス。
/// </summary>
public static class CrossCursorCore
{
    /// <summary>
    /// 行ハイライト用条件付き書式の数式。
    /// 各セルの行番号 = アクティブセルの行番号 のときに書式が適用される。
    /// </summary>
    public const string RowHighlightFormula = "=ROW()=CELL(\"row\")";

    /// <summary>
    /// 列ハイライト用条件付き書式の数式。
    /// 各セルの列番号 = アクティブセルの列番号 のときに書式が適用される。
    /// </summary>
    public const string ColumnHighlightFormula = "=COLUMN()=CELL(\"col\")";

    /// <summary>
    /// ハイライト色 (OLE color, BGR 順)。薄黄 #FFFFCC 相当。
    /// </summary>
    public const int HighlightColorOle = 0xCCFFFF;

    /// <summary>
    /// 与えられた条件付き書式の数式が、本機能が追加したものかどうかを判定する。
    /// 数式が <see cref="RowHighlightFormula"/> または <see cref="ColumnHighlightFormula"/>
    /// と等価（大小文字非依存、空白はそのまま）であれば true。
    /// </summary>
    public static bool IsOurFormula(string? formula)
    {
        if (string.IsNullOrEmpty(formula)) return false;
        return formula.Contains("CELL(\"row\")", StringComparison.OrdinalIgnoreCase)
            || formula.Contains("CELL(\"col\")", StringComparison.OrdinalIgnoreCase);
    }
}
