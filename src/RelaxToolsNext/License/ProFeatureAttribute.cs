using System;

namespace RelaxToolsNext.License;

/// <summary>
/// Pro 階層以上でのみ利用可能な機能を示すマーカ属性。
/// Phase 0 では定義のみ。Phase 1 以降で Roslyn Analyzer による静的検証と
/// 実行時のライセンスチェックを統合予定 (ADR-008)。
/// </summary>
[AttributeUsage(AttributeTargets.Method | AttributeTargets.Class | AttributeTargets.Property)]
public sealed class ProFeatureAttribute : Attribute
{
    public LicenseTier MinimumTier { get; }
    public string? Reason { get; init; }

    public ProFeatureAttribute(LicenseTier minimumTier = LicenseTier.Pro)
    {
        MinimumTier = minimumTier;
    }
}
