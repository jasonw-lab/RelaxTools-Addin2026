using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.ParagraphNumber;

/// <summary>
/// F-MVP-06 段落番号: 選択範囲の各行のセルに、インデント数に応じた階層的段落番号を付与する。
///
/// <para>仕様 (Phase 0、Q-013 解決方針 = インデントベース)</para>
/// <list type="bullet">
///   <item>選択範囲の最初の列の各セルを対象</item>
///   <item>各行の階層レベルは <c>cell.IndentLevel + 1</c> で決定 (インデント 0 = レベル 1)</item>
///   <item><see cref="ParagraphNumberCore.Generate"/> で 1, 1.1, 1.1.1... 形式の番号を計算</item>
///   <item><see cref="ParagraphNumberCore.FormatRow"/> で既存の段落番号を剥がして再付与 (idempotent)</item>
/// </list>
///
/// <para>制限 (Phase 1 へ deferred)</para>
/// <list type="bullet">
///   <item>リボンドロップダウンで「最大階層」を選ぶ UI は未実装 (Q-011 と統合検討)</item>
///   <item>目次自動生成 / 章番号自動追従 (機能比較表 F1-04) は別 Command で Phase 1〜2</item>
///   <item>アンドゥ非対応 (Q-010 共通課題)</item>
/// </list>
/// </summary>
public sealed class ParagraphNumberCommand
{
    public void Execute()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var selection = app.Selection as Excel.Range
            ?? throw new InvalidOperationException("セル範囲が選択されていません。");

        var rowCount = selection.Rows.Count;
        if (rowCount < 1) return;

        // 各行のインデントレベルを取得 → ParagraphNumberCore に渡す level (1 始まり) へ
        var levels = new List<int>(rowCount);
        for (var i = 1; i <= rowCount; i++)
        {
            var cell = (Excel.Range)selection.Cells[i, 1];
            var indent = (int)cell.IndentLevel;          // Excel の IndentLevel は 0 始まり
            levels.Add(Math.Max(1, indent + 1));         // level は 1 以上
        }

        var numbers = ParagraphNumberCore.Generate(levels);

        // 結果を書き戻し
        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            for (var i = 0; i < numbers.Count; i++)
            {
                var cell = (Excel.Range)selection.Cells[i + 1, 1];
                var existing = (cell.Value2 as string) ?? string.Empty;
                cell.Value2 = ParagraphNumberCore.FormatRow(numbers[i], existing);
            }
        }
        finally
        {
            app.ScreenUpdating = screen;
        }

        // NOTE: アンドゥポイント未設定 (Q-010 で Phase 1 へ deferred)
    }
}
