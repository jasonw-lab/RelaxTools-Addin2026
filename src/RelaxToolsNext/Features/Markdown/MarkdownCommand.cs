using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.Markdown;

/// <summary>
/// F1-10 Markdown 変換。Excel 範囲と Markdown テーブルの双方向変換。
/// </summary>
public sealed class MarkdownCommand
{
    public void Execute(MarkdownMode mode)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var selection = app.Selection as Excel.Range
            ?? throw new InvalidOperationException("セルが選択されていません。");

        switch (mode)
        {
            case MarkdownMode.ExcelToMarkdown:
                ExecuteExcelToMd(selection);
                break;
            case MarkdownMode.MarkdownToExcel:
                ExecuteMdToExcel(app, selection);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(mode), mode, "未知の MarkdownMode です。");
        }
    }

    private static void ExecuteExcelToMd(Excel.Range selection)
    {
        var rowCount = selection.Rows.Count;
        var colCount = selection.Columns.Count;
        var values = new string[rowCount, colCount];
        var sheet = (Excel.Worksheet)selection.Worksheet;
        var firstRow = selection.Row;
        var firstCol = selection.Column;
        for (int r = 0; r < rowCount; r++)
        {
            for (int c = 0; c < colCount; c++)
            {
                var cell = (Excel.Range)sheet.Cells[firstRow + r, firstCol + c];
                values[r, c] = cell.Value2?.ToString() ?? string.Empty;
            }
        }
        var md = MarkdownCore.Serialize(values);
        Clipboard.SetText(md);
    }

    private static void ExecuteMdToExcel(Excel.Application app, Excel.Range selection)
    {
        if (!Clipboard.ContainsText()) throw new InvalidOperationException("クリップボードにテキストがありません。");
        var md = Clipboard.GetText();
        var rows = MarkdownCore.Parse(md);
        if (rows.Count == 0) return;

        var maxCols = 0;
        for (int i = 0; i < rows.Count; i++) if (rows[i].Count > maxCols) maxCols = rows[i].Count;
        if (maxCols == 0) return;

        var data = new object[rows.Count, maxCols];
        for (int r = 0; r < rows.Count; r++)
        {
            var row = rows[r];
            for (int c = 0; c < maxCols; c++) data[r, c] = c < row.Count ? row[c] : string.Empty;
        }

        var sheet = (Excel.Worksheet)selection.Worksheet;
        var firstRow = selection.Row;
        var firstCol = selection.Column;
        var dest = (Excel.Range)sheet.Range[
            sheet.Cells[firstRow, firstCol],
            sheet.Cells[firstRow + rows.Count - 1, firstCol + maxCols - 1]];

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            dest.Value2 = data;
        }
        finally
        {
            app.ScreenUpdating = screen;
        }
    }
}
