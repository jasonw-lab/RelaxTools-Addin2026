using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
using RelaxToolsNext.Features.A1Save;
using RelaxToolsNext.Features.BookSplitMerge;
using RelaxToolsNext.Features.CharConvert;
using RelaxToolsNext.Features.CrossCursor;
using RelaxToolsNext.Features.CsvPaste;
using RelaxToolsNext.Features.CsvRead;
using RelaxToolsNext.Features.FileList;
using RelaxToolsNext.Features.GrepSearch;
using RelaxToolsNext.Features.Hanko;
using RelaxToolsNext.Features.Markdown;
using RelaxToolsNext.Features.MergedCellPaste;
using RelaxToolsNext.Features.NameCopy;
using RelaxToolsNext.Features.ParagraphNumber;
using RelaxToolsNext.Features.RowOps;
using RelaxToolsNext.Features.SheetDiff;
using RelaxToolsNext.License;

namespace RelaxToolsNext;

[ComVisible(true)]
public class MyRibbon : ExcelRibbon
{
    public override string GetCustomUI(string RibbonID) => RibbonResources.Ribbon;

    public override object? LoadImage(string imageId)
        => RibbonResources.ResourceManager.GetObject(imageId);

    // F-MVP-02
    public void OnA1Save(IRibbonControl control)
        => SafeRun(() => new A1SaveCommand().Execute());

    // F-MVP-03 (6 variants)
    public void OnCharToHalfWidth(IRibbonControl control)
        => SafeRun(() => new CharConvertCommand().Execute(CharConvertMode.ToHalfWidthAscii));

    public void OnCharToFullWidth(IRibbonControl control)
        => SafeRun(() => new CharConvertCommand().Execute(CharConvertMode.ToFullWidthAscii));

    public void OnCharToUpper(IRibbonControl control)
        => SafeRun(() => new CharConvertCommand().Execute(CharConvertMode.ToUpper));

    public void OnCharToLower(IRibbonControl control)
        => SafeRun(() => new CharConvertCommand().Execute(CharConvertMode.ToLower));

    public void OnCharToHiragana(IRibbonControl control)
        => SafeRun(() => new CharConvertCommand().Execute(CharConvertMode.ToHiragana));

    public void OnCharToKatakana(IRibbonControl control)
        => SafeRun(() => new CharConvertCommand().Execute(CharConvertMode.ToKatakana));

    // F-MVP-04
    public void OnCrossCursorToggle(IRibbonControl control)
        => SafeRun(() => new CrossCursorCommand().Toggle());

    // F-MVP-05
    public void OnHankoCreate(IRibbonControl control)
        => SafeRun(() => new HankoCommand().Execute());

    // F-MVP-06
    public void OnParagraphNumber(IRibbonControl control)
        => SafeRun(() => new ParagraphNumberCommand().Execute());

    // F-MVP-07
    public void OnShowLicenseInfo(IRibbonControl control)
        => SafeRun(() => new LicenseService().ShowInfo());

    // F1-02 名前コピー (4 variants)
    public void OnCopyBookName(IRibbonControl control)
        => SafeRun(() => new NameCopyCommand().Execute(NameCopyMode.BookName));

    public void OnCopyBookFullPath(IRibbonControl control)
        => SafeRun(() => new NameCopyCommand().Execute(NameCopyMode.BookFullPath));

    public void OnCopyBookFullPathUnc(IRibbonControl control)
        => SafeRun(() => new NameCopyCommand().Execute(NameCopyMode.BookFullPathUnc));

    public void OnCopySheetList(IRibbonControl control)
        => SafeRun(() => new NameCopyCommand().Execute(NameCopyMode.SheetList));

    // F1-07 行操作 (4 variants)
    public void OnRowInsert(IRibbonControl control)
        => SafeRun(() => new RowOpsCommand().Execute(RowOpsMode.Insert));

    public void OnRowDuplicate(IRibbonControl control)
        => SafeRun(() => new RowOpsCommand().Execute(RowOpsMode.Duplicate));

    public void OnRowDuplicateN(IRibbonControl control)
        => SafeRun(() => new RowOpsCommand().Execute(RowOpsMode.DuplicateN));

    public void OnRowDelete(IRibbonControl control)
        => SafeRun(() => new RowOpsCommand().Execute(RowOpsMode.Delete));

    // F1-01 結合セル安全コピペ (3 variants, 象徴機能)
    public void OnMergedCopy(IRibbonControl control)
        => SafeRun(() => new MergedCellPasteCommand().Execute(MergedCellMode.Copy));

    public void OnMergedPasteValue(IRibbonControl control)
        => SafeRun(() => new MergedCellPasteCommand().Execute(MergedCellMode.PasteValue));

    public void OnMergedPasteFormula(IRibbonControl control)
        => SafeRun(() => new MergedCellPasteCommand().Execute(MergedCellMode.PasteFormula));

    // F1-09 CSV ペースト
    public void OnCsvPaste(IRibbonControl control)
        => SafeRun(() => new CsvPasteCommand().Execute());

    // F1-08 CSV 読込
    public void OnCsvRead(IRibbonControl control)
        => SafeRun(() => new CsvReadCommand().Execute());

    // F1-06 ファイル一覧
    public void OnFileList(IRibbonControl control)
        => SafeRun(() => new FileListCommand().Execute());

    // F1-10 Markdown 変換 (2 方向)
    public void OnExcelToMarkdown(IRibbonControl control)
        => SafeRun(() => new MarkdownCommand().Execute(MarkdownMode.ExcelToMarkdown));

    public void OnMarkdownToExcel(IRibbonControl control)
        => SafeRun(() => new MarkdownCommand().Execute(MarkdownMode.MarkdownToExcel));

    // F1-05 ブック分割マージ (2 操作)
    public void OnBookSplit(IRibbonControl control)
        => SafeRun(() => new BookSplitMergeCommand().Execute(BookSplitMergeMode.Split));

    public void OnBookMerge(IRibbonControl control)
        => SafeRun(() => new BookSplitMergeCommand().Execute(BookSplitMergeMode.Merge));

    // F1-03 拡張検索 (★象徴機能)
    public void OnGrepSearch(IRibbonControl control)
        => SafeRun(() => new GrepSearchCommand().Execute());

    // F1-04 シート比較 (★象徴機能、MVP + 品質磨き統合)
    public void OnSheetDiff(IRibbonControl control)
        => SafeRun(() => new SheetDiffCommand().Execute());

    private static void SafeRun(Action action)
    {
        try
        {
            action();
        }
        catch (NotImplementedException ex)
        {
            MessageBox.Show(
                $"未実装機能です。\n\n{ex.Message}",
                "RelaxToolsNext (Phase 0)",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"エラーが発生しました。\n\n{ex.GetType().Name}: {ex.Message}",
                "RelaxToolsNext",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
}
