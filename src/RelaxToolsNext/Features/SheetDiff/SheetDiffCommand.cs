using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.SheetDiff;

/// <summary>
/// F1-04 シート比較 (★ Phase 1 象徴機能)。
/// 2 つのシートを選び差分を検出 → 結果シートに表示 + 任意で HTML レポート出力。
/// 性能要求: 10,000 セル × 2 シートで 5 秒以内 (Range.Value2 一括取得で達成)。
/// </summary>
public sealed class SheetDiffCommand
{
    public void Execute()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");

        var sheetNames = workbook.Worksheets.Cast<Excel.Worksheet>()
            .Select(ws => ws.Name).ToList();
        if (sheetNames.Count < 2)
        {
            MessageBox.Show("ブックに 2 つ以上のシートが必要です。",
                "RelaxToolsNext", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var sheetA = Microsoft.VisualBasic.Interaction.InputBox(
            "比較元シート名を入力\n候補: " + string.Join(", ", sheetNames),
            "RelaxToolsNext - シート比較",
            sheetNames[0]);
        if (string.IsNullOrEmpty(sheetA)) return;

        var sheetB = Microsoft.VisualBasic.Interaction.InputBox(
            "比較先シート名を入力\n候補: " + string.Join(", ", sheetNames),
            "RelaxToolsNext - シート比較",
            sheetNames.Count > 1 ? sheetNames[1] : sheetNames[0]);
        if (string.IsNullOrEmpty(sheetB)) return;

        if (!sheetNames.Contains(sheetA) || !sheetNames.Contains(sheetB))
        {
            MessageBox.Show("指定シートが見つかりません。",
                "RelaxToolsNext", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var screen = app.ScreenUpdating;
        var calc = app.Calculation;
        var stopwatch = Stopwatch.StartNew();
        try
        {
            app.ScreenUpdating = false;
            app.Calculation = Excel.XlCalculation.xlCalculationManual;

            var regionA = ReadSheetAsRegion((Excel.Worksheet)workbook.Worksheets[sheetA]);
            var regionB = ReadSheetAsRegion((Excel.Worksheet)workbook.Worksheets[sheetB]);
            var diffs = SheetDiffCore.CompareSheets(regionA, regionB);
            stopwatch.Stop();

            OutputDiffSheet(workbook, sheetA, sheetB, diffs, stopwatch.Elapsed);

            // HTML レポート出力 (S11 品質磨き、任意)
            if (MessageBox.Show(
                    $"HTML レポートを出力しますか？\n(差分 {diffs.Count} 件)",
                    "RelaxToolsNext", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
                == DialogResult.Yes)
            {
                var html = SheetDiffCore.BuildHtmlReport(sheetA, sheetB, diffs);
                using var dlg = new SaveFileDialog
                {
                    Title = "HTML レポートの保存先",
                    Filter = "HTML (*.html)|*.html",
                    FileName = $"SheetDiff_{DateTime.Now:yyyyMMdd_HHmmss}.html",
                };
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    File.WriteAllText(dlg.FileName, html);
                    MessageBox.Show("レポートを保存しました: " + dlg.FileName,
                        "RelaxToolsNext", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
        finally
        {
            app.ScreenUpdating = screen;
            app.Calculation = calc;
        }
    }

    private static SheetRegion ReadSheetAsRegion(Excel.Worksheet ws)
    {
        var used = ws.UsedRange;
        if (used is null) return new SheetRegion(1, 1, new string?[0, 0]);
        var rows = used.Rows.Count;
        var cols = used.Columns.Count;
        var startRow = used.Row;
        var startCol = used.Column;

        var arr = new string?[rows, cols];
        object? raw = used.Value2;
        if (raw is null) return new SheetRegion(startRow, startCol, arr);

        if (rows == 1 && cols == 1)
        {
            arr[0, 0] = raw.ToString();
            return new SheetRegion(startRow, startCol, arr);
        }

        var src = (object[,])raw;
        for (int r = 1; r <= rows; r++)
        {
            for (int c = 1; c <= cols; c++)
            {
                arr[r - 1, c - 1] = src[r, c]?.ToString();
            }
        }
        return new SheetRegion(startRow, startCol, arr);
    }

    private static void OutputDiffSheet(Excel.Workbook workbook, string sheetA, string sheetB,
        System.Collections.Generic.IReadOnlyList<DiffEntry> diffs, TimeSpan elapsed)
    {
        var sheet = (Excel.Worksheet)workbook.Worksheets.Add();
        sheet.Name = "Diff_" + DateTime.Now.ToString("HHmmss");

        var data = new object[diffs.Count + 2, 3];
        data[0, 0] = $"比較: {sheetA} ↔ {sheetB}";
        data[0, 1] = $"差分 {diffs.Count} 件";
        data[0, 2] = $"所要 {elapsed.TotalSeconds:F2} 秒";
        data[1, 0] = "位置";
        data[1, 1] = sheetA;
        data[1, 2] = sheetB;
        for (int i = 0; i < diffs.Count; i++)
        {
            data[i + 2, 0] = $"R{diffs[i].Row}C{diffs[i].Col}";
            data[i + 2, 1] = diffs[i].ValueA;
            data[i + 2, 2] = diffs[i].ValueB;
        }
        var dest = (Excel.Range)sheet.Range[sheet.Cells[1, 1], sheet.Cells[diffs.Count + 2, 3]];
        dest.Value2 = data;
        ((Excel.Range)sheet.Rows[2]).Font.Bold = true;
    }
}
