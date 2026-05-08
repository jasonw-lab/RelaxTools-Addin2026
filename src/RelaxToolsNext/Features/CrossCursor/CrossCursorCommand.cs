using System;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.CrossCursor;

/// <summary>
/// F-MVP-04 十字カーソル: アクティブシートに行/列ハイライトの条件付き書式を追加/削除する。
///
/// <para>仕様 (Phase 0)</para>
/// <list type="bullet">
///   <item>トグル ON: 全セルに 2 つの条件付き書式 (行/列) を追加し、ハイライト色を適用</item>
///   <item>トグル OFF: 自機能が追加した CF (<see cref="CrossCursorCore.IsOurFormula"/> で判定) のみ削除</item>
///   <item>状態はブック名単位で保持 (<see cref="CrossCursorState"/>)</item>
///   <item>SelectionChange イベント連動は Phase 1 (Q-T02 / Excel-DNA イベント購読) で実装</item>
/// </list>
///
/// <para>制限</para>
/// <list type="bullet">
///   <item>SelectionChange でハイライトが追従しない (CELL() の再計算は F9 / 編集時のみ)</item>
///   <item>ブック名の重複・リネームは状態キーの衝突を起こしうる (Phase 1 で FullName 化)</item>
///   <item>大きいシートでの CF 適用は数百ms オーダー (要件 §7.1 内)</item>
/// </list>
/// </summary>
public sealed class CrossCursorCommand
{
    // Phase 0 では static で十分。Phase 1 で DI 注入 (Q-T02) に切替え。
    private static readonly CrossCursorState _state = new();

    public void Toggle()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");
        var sheet = workbook.ActiveSheet as Excel.Worksheet
            ?? throw new InvalidOperationException("アクティブシートがありません。");

        var key = workbook.Name;
        var newEnabled = _state.Toggle(key);
        var range = sheet.Cells;

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            if (newEnabled)
                ApplyCrossCursorCF(range);
            else
                RemoveCrossCursorCF(range);
        }
        finally
        {
            app.ScreenUpdating = screen;
        }
    }

    private static void ApplyCrossCursorCF(Excel.Range range)
    {
        // 行ハイライト
        var rowCf = (Excel.FormatCondition)range.FormatConditions.Add(
            Type: Excel.XlFormatConditionType.xlExpression,
            Operator: Type.Missing,
            Formula1: CrossCursorCore.RowHighlightFormula);
        rowCf.Interior.Color = CrossCursorCore.HighlightColorOle;

        // 列ハイライト
        var colCf = (Excel.FormatCondition)range.FormatConditions.Add(
            Type: Excel.XlFormatConditionType.xlExpression,
            Operator: Type.Missing,
            Formula1: CrossCursorCore.ColumnHighlightFormula);
        colCf.Interior.Color = CrossCursorCore.HighlightColorOle;
    }

    private static void RemoveCrossCursorCF(Excel.Range range)
    {
        var cfs = range.FormatConditions;
        // 末尾から削除して index ずれを防ぐ
        for (var i = cfs.Count; i >= 1; i--)
        {
            if (cfs[i] is Excel.FormatCondition cf
                && CrossCursorCore.IsOurFormula(cf.Formula1))
            {
                cf.Delete();
            }
        }
    }
}
