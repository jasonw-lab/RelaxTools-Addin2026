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

        AssertGroup(tab, "grpCell", "セル操作");
        AssertGroup(tab, "grpString", "文字列処理");
        AssertGroup(tab, "grpFormat", "データ整形");
        AssertGroup(tab, "grpSettings", "設定");

        var buttons = tab.Descendants(CustomUiNs + "button").ToList();
        // Phase 0 で 11 ボタン、Phase 1 以降で追加され続けるため下限のみ検証
        Assert.True(buttons.Count >= 11, $"ボタン数 {buttons.Count} は Phase 0 基準 11 未満です。");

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
