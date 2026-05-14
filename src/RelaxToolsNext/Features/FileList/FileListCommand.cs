using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.FileList;

/// <summary>
/// F1-06 ファイル一覧。フォルダ選択 → ファイル走査 → 新規シートに ファイル名 / フルパス / 更新日時 / サイズ 出力。
/// </summary>
public sealed class FileListCommand
{
    public void Execute()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");

        using var dlg = new FolderBrowserDialog
        {
            Description = "ファイル一覧を取得するフォルダを選択",
            ShowNewFolderButton = false,
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        var recursive = MessageBox.Show(
            "サブフォルダも再帰的に走査しますか？",
            "RelaxToolsNext - ファイル一覧",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question) == DialogResult.Yes;

        var extInput = Microsoft.VisualBasic.Interaction.InputBox(
            "拡張子フィルタをカンマ区切りで入力 (例: xlsx,docx,pdf)。空で全ファイル。",
            "RelaxToolsNext - 拡張子フィルタ",
            "");
        var extensions = FileListCore.NormalizeExtensions(extInput);

        var entries = FileListCore.Enumerate(dlg.SelectedPath, recursive, extensions);
        if (entries.Count == 0)
        {
            MessageBox.Show("該当ファイルがありません。", "RelaxToolsNext",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var data = new object[entries.Count + 1, 4];
        data[0, 0] = "ファイル名";
        data[0, 1] = "フルパス";
        data[0, 2] = "更新日時";
        data[0, 3] = "サイズ (バイト)";
        for (int i = 0; i < entries.Count; i++)
        {
            data[i + 1, 0] = entries[i].Name;
            data[i + 1, 1] = entries[i].FullPath;
            data[i + 1, 2] = entries[i].LastWriteTime;
            data[i + 1, 3] = entries[i].Size;
        }

        var sheet = (Excel.Worksheet)workbook.Worksheets.Add();
        sheet.Name = "FileList_" + DateTime.Now.ToString("HHmmss");
        var dest = (Excel.Range)sheet.Range[
            sheet.Cells[1, 1],
            sheet.Cells[entries.Count + 1, 4]];

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            dest.Value2 = data;
            ((Excel.Range)sheet.Rows[1]).Font.Bold = true;
        }
        finally
        {
            app.ScreenUpdating = screen;
        }
    }
}
