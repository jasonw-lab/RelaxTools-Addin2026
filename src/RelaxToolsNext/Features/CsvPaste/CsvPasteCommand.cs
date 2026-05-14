using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.CsvPaste;

/// <summary>
/// F1-09 CSV ペースト。クリップボードテキストを CSV/TSV として解析し、
/// 選択セル基点で 2 次元展開する。
/// </summary>
public sealed class CsvPasteCommand
{
    public void Execute()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var activeCell = app.ActiveCell
            ?? throw new InvalidOperationException("セルが選択されていません。");

        if (!Clipboard.ContainsText())
        {
            throw new InvalidOperationException("クリップボードにテキストがありません。");
        }
        var text = Clipboard.GetText();
        var rows = CsvPasteCore.Parse(text);
        if (rows.Count == 0) return;

        var maxCols = 0;
        for (int i = 0; i < rows.Count; i++)
        {
            if (rows[i].Count > maxCols) maxCols = rows[i].Count;
        }
        if (maxCols == 0) return;

        // 2 次元配列を構築 (Excel に渡す object[,] は 1-based)
        var data = new object[rows.Count, maxCols];
        for (int r = 0; r < rows.Count; r++)
        {
            var row = rows[r];
            for (int c = 0; c < maxCols; c++)
            {
                data[r, c] = c < row.Count ? row[c] : string.Empty;
            }
        }

        var firstRow = activeCell.Row;
        var firstCol = activeCell.Column;
        var sheet = (Excel.Worksheet)activeCell.Worksheet;
        var destination = (Excel.Range)sheet.Range[
            sheet.Cells[firstRow, firstCol],
            sheet.Cells[firstRow + rows.Count - 1, firstCol + maxCols - 1]];

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            destination.Value2 = data;
        }
        finally
        {
            app.ScreenUpdating = screen;
        }
    }
}
