using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
using RelaxToolsNext.Features.A1Save;
using RelaxToolsNext.Features.CharConvert;
using RelaxToolsNext.Features.CrossCursor;
using RelaxToolsNext.Features.Hanko;
using RelaxToolsNext.Features.NameCopy;
using RelaxToolsNext.Features.ParagraphNumber;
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
