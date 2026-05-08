using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.A1Save;

/// <summary>
/// F-MVP-02: 全シートのカーソルを A1 に揃え、ズーム 100% / 標準ビュー / 最初のシートをアクティブにし、上書き保存する。
/// </summary>
public sealed class A1SaveCommand
{
    public void Execute()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");

        var infos = new List<SheetInfo>();
        foreach (Excel.Worksheet ws in workbook.Worksheets)
        {
            var visible = ws.Visible == Excel.XlSheetVisibility.xlSheetVisible;
            // Excel の Worksheet.ProtectContents はシート保護状態を示す
            var protectedFlag = ws.ProtectContents;
            infos.Add(new SheetInfo(ws.Name, visible, protectedFlag));
        }

        var targetNames = A1SaveCore.SelectTargetSheets(infos);
        var activeName = A1SaveCore.SelectActiveSheet(infos);

        var screen = app.ScreenUpdating;
        var calc = app.Calculation;
        try
        {
            app.ScreenUpdating = false;
            app.Calculation = Excel.XlCalculation.xlCalculationManual;

            foreach (Excel.Worksheet ws in workbook.Worksheets)
            {
                if (!targetNames.Contains(ws.Name)) continue;

                ws.Activate();
                // 表示モードを標準ビューに、ズーム 100% に
                if (app.ActiveWindow != null)
                {
                    app.ActiveWindow.View = Excel.XlWindowView.xlNormalView;
                    app.ActiveWindow.Zoom = 100;
                }
                ws.Range["A1"].Select();
            }

            if (activeName != null)
            {
                ((Excel.Worksheet)workbook.Worksheets[activeName]).Activate();
            }

            workbook.Save();
        }
        finally
        {
            app.ScreenUpdating = screen;
            app.Calculation = calc;
        }
    }
}
