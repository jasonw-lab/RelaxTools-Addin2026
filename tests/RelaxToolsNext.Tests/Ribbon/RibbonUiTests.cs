using System.Xml.Linq;
using RelaxToolsNext;

namespace RelaxToolsNext.Tests.Ribbon;

public class RibbonUiTests
{
    private static readonly XNamespace CustomUiNs = "http://schemas.microsoft.com/office/2009/07/customui";

    [Fact]
    public void GetCustomUI_DefinesMvpMainAddInGroupsAndButtons()
    {
        var xml = new MyRibbon().GetCustomUI("Microsoft.Excel.Workbook");
        var doc = XDocument.Parse(xml);

        var tab = Assert.Single(
            doc.Descendants(CustomUiNs + "tab"),
            e => (string?)e.Attribute("id") == "tabRelaxTools");
        Assert.Equal("RelaxToolsNext", (string?)tab.Attribute("label"));

        // --- Phase 0 グループ ---
        AssertGroup(tab, "grpCell", "セル操作");
        AssertGroup(tab, "grpString", "文字列処理");
        AssertGroup(tab, "grpFormat", "データ整形");
        AssertGroup(tab, "grpSettings", "設定");

        // --- Phase 1 グループ ---
        AssertGroup(tab, "grpNameCopy", "名前コピー");
        AssertGroup(tab, "grpRowOps", "行操作");
        AssertGroup(tab, "grpMergedPaste", "結合セル安全コピペ");
        AssertGroup(tab, "grpCsvPaste", "CSV / 入出力");
        AssertGroup(tab, "grpMarkdown", "Markdown");
        AssertGroup(tab, "grpBookOps", "ブック");
        AssertGroup(tab, "grpSearchDiff", "検索 / 比較");

        var buttons = tab.Descendants(CustomUiNs + "button").ToList();
        // Phase 0 で 11 ボタン、Phase 1 で追加。Phase 1 完了時点で 29 ボタン以上は維持
        Assert.True(buttons.Count >= 11, $"ボタン数 {buttons.Count} は Phase 0 基準 11 未満です。");

        // --- Phase 0 ボタン ---
        AssertButton(tab, "btnA1Save", "全シートA1保存", "OnA1Save", "large");
        AssertButton(tab, "btnCrossCursor", "十字カーソル", "OnCrossCursorToggle", "large");
        AssertButton(tab, "btnHanko", "認め印", "OnHankoCreate", "large");
        AssertButton(tab, "btnHalfWidth", "半角化", "OnCharToHalfWidth");
        AssertButton(tab, "btnFullWidth", "全角化", "OnCharToFullWidth");
        AssertButton(tab, "btnUpper", "大文字化", "OnCharToUpper");
        AssertButton(tab, "btnLower", "小文字化", "OnCharToLower");
        AssertButton(tab, "btnToHiragana", "カナ→ひら", "OnCharToHiragana");
        AssertButton(tab, "btnToKatakana", "ひら→カナ", "OnCharToKatakana");
        AssertButton(tab, "btnParaNumber", "段落番号", "OnParagraphNumber", "large");
        AssertButton(tab, "btnLicense", "ライセンス情報", "OnShowLicenseInfo");

        // --- Phase 1 ボタン (F1-02 名前コピー 4 variants) ---
        AssertButton(tab, "btnCopyBookName", "ブック名", "OnCopyBookName");
        AssertButton(tab, "btnCopyBookFullPath", "フルパス", "OnCopyBookFullPath");
        AssertButton(tab, "btnCopyBookFullPathUnc", "フルパス(UNC)", "OnCopyBookFullPathUnc");
        AssertButton(tab, "btnCopySheetList", "シート名一覧", "OnCopySheetList");

        // --- Phase 1 ボタン (F1-07 行操作 4 variants) ---
        AssertButton(tab, "btnRowInsert", "行挿入", "OnRowInsert");
        AssertButton(tab, "btnRowDuplicate", "行複製", "OnRowDuplicate");
        AssertButton(tab, "btnRowDuplicateN", "N行複製", "OnRowDuplicateN");
        AssertButton(tab, "btnRowDelete", "行削除", "OnRowDelete");

        // --- Phase 1 ボタン (F1-01 結合セル安全コピペ 象徴機能 3 variants) ---
        AssertButton(tab, "btnMergedCopy", "結合コピー", "OnMergedCopy", "large");
        AssertButton(tab, "btnMergedPasteVal", "値ペースト", "OnMergedPasteValue");
        AssertButton(tab, "btnMergedPasteFx", "数式ペースト", "OnMergedPasteFormula");

        // --- Phase 1 ボタン (CSV / I/O 3 機能) ---
        AssertButton(tab, "btnCsvPaste", "CSVペースト", "OnCsvPaste");
        AssertButton(tab, "btnCsvRead", "CSV読込", "OnCsvRead");
        AssertButton(tab, "btnFileList", "ファイル一覧", "OnFileList");

        // --- Phase 1 ボタン (F1-10 Markdown 2 方向) ---
        AssertButton(tab, "btnMdToExcel", "MD→Excel", "OnMarkdownToExcel");
        AssertButton(tab, "btnExcelToMd", "Excel→MD", "OnExcelToMarkdown");

        // --- Phase 1 ボタン (F1-05 ブック分割マージ 2 操作) ---
        AssertButton(tab, "btnBookSplit", "ブック分割", "OnBookSplit");
        AssertButton(tab, "btnBookMerge", "ブックマージ", "OnBookMerge");

        // --- Phase 1 ボタン (F1-03 拡張検索 / F1-04 シート比較 象徴機能) ---
        AssertButton(tab, "btnGrepSearch", "拡張検索", "OnGrepSearch", "large");
        AssertButton(tab, "btnSheetDiff", "シート比較", "OnSheetDiff", "large");
    }

    private static void AssertGroup(XElement tab, string id, string label)
    {
        var group = Assert.Single(
            tab.Elements(CustomUiNs + "group"),
            e => (string?)e.Attribute("id") == id);

        Assert.Equal(label, (string?)group.Attribute("label"));
    }

    private static void AssertButton(
        XElement tab,
        string id,
        string label,
        string onAction,
        string? size = null)
    {
        var button = Assert.Single(
            tab.Descendants(CustomUiNs + "button"),
            e => (string?)e.Attribute("id") == id);

        Assert.Equal(label, (string?)button.Attribute("label"));
        Assert.Equal(onAction, (string?)button.Attribute("onAction"));
        Assert.Equal(size, (string?)button.Attribute("size"));

        var method = typeof(MyRibbon).GetMethod(onAction);
        Assert.NotNull(method);
        Assert.Single(method.GetParameters());
    }
}
