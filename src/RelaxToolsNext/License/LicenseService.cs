using System.Windows.Forms;

namespace RelaxToolsNext.License;

/// <summary>
/// ライセンス認証サービス（F-MVP-07）。
/// Phase 0 ではスケルトン実装。Phase 3 で HWID + オンライン認証 + 30 日オフライン猶予を実装予定 (ADR-006)。
/// </summary>
public sealed class LicenseService
{
    /// <summary>
    /// 現在のライセンス階層を取得する。Phase 0 では常に <see cref="LicenseTier.Free"/> を返す。
    /// </summary>
    public LicenseTier GetTier() => LicenseTier.Free;

    /// <summary>
    /// ライセンス情報ダイアログを表示する。
    /// </summary>
    public void ShowInfo()
    {
        var tier = GetTier();
        MessageBox.Show(
            $"RelaxToolsNext (Phase 0 MVP)\n\nライセンス階層: {tier}\n\nPhase 3 でオンライン認証 + HWID 紐付けを実装予定です (ADR-006)。",
            "ライセンス情報",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }
}
