using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.NameCopy;

/// <summary>
/// F1-02 名前コピー。ActiveWorkbook の名称・パス・シート名一覧をクリップボードへ。
/// </summary>
public sealed class NameCopyCommand
{
    public void Execute(NameCopyMode mode)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");

        string text = mode switch
        {
            NameCopyMode.BookName => workbook.Name,
            NameCopyMode.BookFullPath => workbook.FullName,
            NameCopyMode.BookFullPathUnc => NameCopyCore.ToUncPath(workbook.FullName, ResolveDriveToUnc),
            NameCopyMode.SheetList => NameCopyCore.FormatSheetList(CollectSheetNames(workbook)),
            _ => throw new ArgumentOutOfRangeException(nameof(mode), mode, "未知の NameCopyMode です。"),
        };

        Clipboard.SetText(text);
    }

    private static IReadOnlyList<string> CollectSheetNames(Excel.Workbook workbook)
    {
        var names = new List<string>();
        foreach (Excel.Worksheet ws in workbook.Worksheets)
        {
            names.Add(ws.Name);
        }
        return names;
    }

    /// <summary>
    /// Win32 <c>WNetGetUniversalName</c> を用いてドライブレターを UNC ルートに解決する。
    /// ローカルドライブ・未マップの場合は null を返す。
    /// </summary>
    private static string? ResolveDriveToUnc(string driveLetter)
    {
        try
        {
            var local = driveLetter + @":\";
            uint bufferSize = 1024;
            var buffer = Marshal.AllocHGlobal((int)bufferSize);
            try
            {
                int result = WNetGetUniversalName(local, UNIVERSAL_NAME_INFO_LEVEL, buffer, ref bufferSize);
                if (result != NO_ERROR) return null;

                var info = Marshal.PtrToStructure<UNIVERSAL_NAME_INFO>(buffer);
                var unc = info.lpUniversalName;
                if (string.IsNullOrEmpty(unc)) return null;

                // 末尾の "\" を除去 (例: \\server\share\ → \\server\share)
                return unc.TrimEnd('\\');
            }
            finally
            {
                Marshal.FreeHGlobal(buffer);
            }
        }
        catch
        {
            return null;
        }
    }

    private const int UNIVERSAL_NAME_INFO_LEVEL = 1;
    private const int NO_ERROR = 0;

    [DllImport("mpr.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int WNetGetUniversalName(
        string lpLocalPath,
        int dwInfoLevel,
        IntPtr lpBuffer,
        ref uint lpBufferSize);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct UNIVERSAL_NAME_INFO
    {
        [MarshalAs(UnmanagedType.LPWStr)]
        public string lpUniversalName;
    }
}
