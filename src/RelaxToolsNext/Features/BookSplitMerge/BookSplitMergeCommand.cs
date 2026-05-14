using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.BookSplitMerge;

/// <summary>
/// F1-05 ブック分割マージ。Split / Merge の 2 操作。
/// </summary>
public sealed class BookSplitMergeCommand
{
    public void Execute(BookSplitMergeMode mode)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        switch (mode)
        {
            case BookSplitMergeMode.Split:
                ExecuteSplit(app);
                break;
            case BookSplitMergeMode.Merge:
                ExecuteMerge(app);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(mode), mode, "未知の BookSplitMergeMode です。");
        }
    }

    private static void ExecuteSplit(Excel.Application app)
    {
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");
        using var dlg = new FolderBrowserDialog
        {
            Description = "分割した各シートを保存するフォルダを選択",
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        var folder = dlg.SelectedPath;
        // 同一実行内 + 既存ファイル両方を回避するための重複チェック (大小区別なし、Windows FS 準拠)
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        var screen = app.ScreenUpdating;
        var alerts = app.DisplayAlerts;
        try
        {
            app.ScreenUpdating = false;
            app.DisplayAlerts = false;

            foreach (Excel.Worksheet ws in workbook.Worksheets)
            {
                // 単一シートを別ブックにコピー
                ws.Copy();
                var newWb = app.ActiveWorkbook;
                var sanitized = BookSplitMergeCore.SanitizeSheetName(ws.Name);
                // 31 文字制限はシート名側、ファイル名は OS 制約のみ。サニタイズ後の名前は安全。
                var path = BookSplitMergeCore.MakeUniqueFilePath(folder, sanitized, ".xlsx", taken);
                newWb.SaveAs(path, Excel.XlFileFormat.xlOpenXMLWorkbook);
                newWb.Close(SaveChanges: false);
            }
            MessageBox.Show($"分割完了: {folder}\n出力 {taken.Count} ファイル", "RelaxToolsNext",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        finally
        {
            app.ScreenUpdating = screen;
            app.DisplayAlerts = alerts;
        }
    }

    private static void ExecuteMerge(Excel.Application app)
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "マージするブックが入ったフォルダを選択",
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        var sources = BookSplitMergeCore.EnumerateMergeSources(dlg.SelectedPath);
        if (sources.Count == 0)
        {
            MessageBox.Show("マージ対象 (.xlsx/.xls) が見つかりません。", "RelaxToolsNext",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var screen = app.ScreenUpdating;
        var alerts = app.DisplayAlerts;
        try
        {
            app.ScreenUpdating = false;
            app.DisplayAlerts = false;

            var target = app.Workbooks.Add();
            // 既定の空シートを後で削除するため、まず追加してから消す
            var defaultSheetName = ((Excel.Worksheet)target.Worksheets[1]).Name;
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { defaultSheetName };

            foreach (var src in sources)
            {
                var srcWb = app.Workbooks.Open(src, ReadOnly: true);
                try
                {
                    foreach (Excel.Worksheet ws in srcWb.Worksheets)
                    {
                        var unique = BookSplitMergeCore.MakeUniqueSheetName(ws.Name, taken);
                        ws.Copy(After: target.Worksheets[target.Worksheets.Count]);
                        var added = (Excel.Worksheet)target.Worksheets[target.Worksheets.Count];
                        added.Name = unique;
                        taken.Add(unique);
                    }
                }
                finally
                {
                    srcWb.Close(SaveChanges: false);
                }
            }

            // 既定の空シートを削除
            ((Excel.Worksheet)target.Worksheets[defaultSheetName]).Delete();
        }
        finally
        {
            app.ScreenUpdating = screen;
            app.DisplayAlerts = alerts;
        }
    }
}
