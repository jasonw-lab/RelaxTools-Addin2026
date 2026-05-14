using System;
using System.Text;
using System.Windows.Forms;
using ExcelDna.Integration;
using RelaxToolsNext.Features.CsvPaste;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.CsvRead;

/// <summary>
/// F1-08 CSV 読込。OpenFileDialog でファイル選択 → エンコード自動判定 → 新規シートに展開。
/// </summary>
public sealed class CsvReadCommand
{
    public void Execute()
    {
        // Encoding.GetEncoding(932) を使う前に CodePages プロバイダ登録 (UTF8 SDK で必要)
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        var app = (Excel.Application)ExcelDnaUtil.Application;
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");

        using var dlg = new OpenFileDialog
        {
            Title = "CSV/TSV ファイルを選択",
            Filter = "CSV/TSV (*.csv;*.tsv;*.txt)|*.csv;*.tsv;*.txt|すべて (*.*)|*.*",
            CheckFileExists = true,
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        var text = CsvReadCore.ReadFile(dlg.FileName);
        var rows = CsvPasteCore.Parse(text);
        if (rows.Count == 0) return;

        var maxCols = 0;
        for (int i = 0; i < rows.Count; i++)
            if (rows[i].Count > maxCols) maxCols = rows[i].Count;
        if (maxCols == 0) return;

        var data = new object[rows.Count, maxCols];
        for (int r = 0; r < rows.Count; r++)
        {
            var row = rows[r];
            for (int c = 0; c < maxCols; c++)
                data[r, c] = c < row.Count ? row[c] : string.Empty;
        }

        var sheetName = MakeUniqueSheetName(workbook, System.IO.Path.GetFileNameWithoutExtension(dlg.FileName));
        var newSheet = (Excel.Worksheet)workbook.Worksheets.Add();
        newSheet.Name = sheetName;

        var destination = (Excel.Range)newSheet.Range[
            newSheet.Cells[1, 1],
            newSheet.Cells[rows.Count, maxCols]];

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

    private static string MakeUniqueSheetName(Excel.Workbook workbook, string baseName)
    {
        // Excel シート名: 31 文字以内、`/\?*[]:` 不可
        var sanitized = SanitizeSheetName(baseName);
        if (sanitized.Length > 28) sanitized = sanitized.Substring(0, 28);
        var name = sanitized;
        int i = 2;
        while (SheetExists(workbook, name))
        {
            name = $"{sanitized}_{i++}";
            if (name.Length > 31) name = name.Substring(0, 31);
        }
        return name;
    }

    private static bool SheetExists(Excel.Workbook workbook, string name)
    {
        foreach (Excel.Worksheet ws in workbook.Worksheets)
            if (string.Equals(ws.Name, name, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    private static string SanitizeSheetName(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return "CSV";
        foreach (var bad in new[] { '/', '\\', '?', '*', '[', ']', ':' })
            s = s.Replace(bad, '_');
        return s;
    }
}
