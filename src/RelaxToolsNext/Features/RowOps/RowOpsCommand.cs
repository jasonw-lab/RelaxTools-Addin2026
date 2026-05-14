using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.RowOps;

/// <summary>
/// F1-07 行操作。挿入 / 複製 / N 行複製 / 削除 の 4 操作。
/// Excel 標準の Rows.Insert / Copy / Delete を呼ぶため、行単位の結合は自然に保持される。
/// </summary>
public sealed class RowOpsCommand
{
    public void Execute(RowOpsMode mode)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var selection = app.Selection as Excel.Range
            ?? throw new InvalidOperationException("セルが選択されていません。");
        var sheet = (Excel.Worksheet)selection.Worksheet;

        var firstRow = selection.Row;
        var rowCount = selection.Rows.Count;
        var entireRows = (Excel.Range)sheet.Rows[$"{firstRow}:{firstRow + rowCount - 1}"];

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            switch (mode)
            {
                case RowOpsMode.Insert:
                    entireRows.Insert(Excel.XlInsertShiftDirection.xlShiftDown,
                        Excel.XlInsertFormatOrigin.xlFormatFromLeftOrAbove);
                    break;

                case RowOpsMode.Duplicate:
                    DuplicateRows(sheet, entireRows, firstRow, rowCount, 1);
                    break;

                case RowOpsMode.DuplicateN:
                    var n = PromptForDuplicateN();
                    if (n is null) return; // ユーザーキャンセル
                    RowOpsCore.ValidateDuplicateN(n.Value);
                    DuplicateRows(sheet, entireRows, firstRow, rowCount, n.Value);
                    break;

                case RowOpsMode.Delete:
                    entireRows.Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
                    break;

                default:
                    throw new ArgumentOutOfRangeException(nameof(mode), mode, "未知の RowOpsMode です。");
            }
        }
        finally
        {
            app.ScreenUpdating = screen;
        }
    }

    private static void DuplicateRows(Excel.Worksheet sheet, Excel.Range sourceRows, int firstRow, int rowCount, int times)
    {
        var (insertStart, insertEnd) = RowOpsCore.CalculateDuplicateRange(firstRow, rowCount, times);
        sourceRows.Copy();
        var dest = (Excel.Range)sheet.Rows[$"{insertStart}:{insertEnd}"];
        dest.Insert(Excel.XlInsertShiftDirection.xlShiftDown,
            Excel.XlInsertFormatOrigin.xlFormatFromLeftOrAbove);
        // Excel のコピーモードを解除
        ((Excel.Application)sheet.Application).CutCopyMode = (Excel.XlCutCopyMode)0;
    }

    private static int? PromptForDuplicateN()
    {
        var input = Microsoft.VisualBasic.Interaction.InputBox(
            $"行を複製する回数を入力してください (1〜{RowOpsCore.MaxDuplicateN})",
            "RelaxToolsNext - N 行複製",
            "1");

        if (string.IsNullOrWhiteSpace(input)) return null;
        if (!int.TryParse(input.Trim(), out var n))
        {
            MessageBox.Show("数値を入力してください。", "RelaxToolsNext",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return null;
        }
        return n;
    }
}
