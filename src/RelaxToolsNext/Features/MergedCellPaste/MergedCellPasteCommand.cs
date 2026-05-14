using System;
using System.Collections.Generic;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.MergedCellPaste;

/// <summary>
/// F1-01 結合セル安全コピペ。
/// Copy: 選択範囲を TSV にしてクリップボードへ。結合セルはアンカー値のみ。
/// PasteValue / PasteFormula: クリップボード TSV を選択範囲に展開。結合セルはアンカーのみに書き込む。
/// </summary>
public sealed class MergedCellPasteCommand
{
    public void Execute(MergedCellMode mode)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var selection = app.Selection as Excel.Range
            ?? throw new InvalidOperationException("セルが選択されていません。");

        switch (mode)
        {
            case MergedCellMode.Copy:
                ExecuteCopy(selection);
                break;
            case MergedCellMode.PasteValue:
                ExecutePaste(app, selection, isFormula: false);
                break;
            case MergedCellMode.PasteFormula:
                ExecutePaste(app, selection, isFormula: true);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(mode), mode, "未知の MergedCellMode です。");
        }
    }

    private static void ExecuteCopy(Excel.Range selection)
    {
        var firstRow = selection.Row;
        var firstCol = selection.Column;
        var rowCount = selection.Rows.Count;
        var colCount = selection.Columns.Count;

        var values = new string[rowCount, colCount];
        var isAnchor = new bool[rowCount, colCount];

        var sheet = (Excel.Worksheet)selection.Worksheet;
        for (int r = 0; r < rowCount; r++)
        {
            for (int c = 0; c < colCount; c++)
            {
                var cell = (Excel.Range)sheet.Cells[firstRow + r, firstCol + c];
                isAnchor[r, c] = IsAnchorCell(cell);
                if (isAnchor[r, c])
                {
                    values[r, c] = cell.Value2?.ToString() ?? string.Empty;
                }
                else
                {
                    values[r, c] = string.Empty;
                }
            }
        }

        var tsv = MergedCellPasteCore.Serialize(values, isAnchor);
        Clipboard.SetText(tsv);
    }

    private static void ExecutePaste(Excel.Application app, Excel.Range selection, bool isFormula)
    {
        if (!Clipboard.ContainsText())
        {
            throw new InvalidOperationException("クリップボードにテキストがありません。");
        }
        var tsv = Clipboard.GetText();
        var parsed = MergedCellPasteCore.Parse(tsv);
        if (parsed.Count == 0) return;

        var sheet = (Excel.Worksheet)selection.Worksheet;
        var firstRow = selection.Row;
        var firstCol = selection.Column;
        var rowCount = selection.Rows.Count;
        var colCount = selection.Columns.Count;

        var isAnchor = new bool[rowCount, colCount];
        for (int r = 0; r < rowCount; r++)
        {
            for (int c = 0; c < colCount; c++)
            {
                var cell = (Excel.Range)sheet.Cells[firstRow + r, firstCol + c];
                isAnchor[r, c] = IsAnchorCell(cell);
            }
        }

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            foreach (var (r, c) in MergedCellPasteCore.WritableCells(rowCount, colCount, isAnchor))
            {
                if (r >= parsed.Count) continue;
                var row = parsed[r];
                if (c >= row.Count) continue;
                var value = row[c];

                var cell = (Excel.Range)sheet.Cells[firstRow + r, firstCol + c];
                if (isFormula && value.StartsWith("=", StringComparison.Ordinal))
                {
                    cell.Formula = value;
                }
                else
                {
                    cell.Value2 = value;
                }
            }
        }
        finally
        {
            app.ScreenUpdating = screen;
        }
    }

    private static bool IsAnchorCell(Excel.Range cell)
    {
        // 非結合セル または 結合範囲の左上 (MergeArea.Item(1,1) == cell)
        bool merged;
        try { merged = (bool)cell.MergeCells; }
        catch { merged = false; } // 混在範囲では bool 取得不能だが、cell は単一なので安全寄りに false
        if (!merged) return true;
        var anchor = (Excel.Range)cell.MergeArea.Cells[1, 1];
        return anchor.Address == cell.Address;
    }
}
