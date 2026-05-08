using RelaxToolsNext.License;

namespace RelaxToolsNext.Tests.License;

public class LicenseServiceTests
{
    [Fact]
    public void GetTier_Phase0_AlwaysReturnsFree()
    {
        var service = new LicenseService();
        Assert.Equal(LicenseTier.Free, service.GetTier());
    }

    [Fact]
    public void ProFeatureAttribute_DefaultMinimumTierIsPro()
    {
        var attr = new ProFeatureAttribute();
        Assert.Equal(LicenseTier.Pro, attr.MinimumTier);
    }

    [Fact]
    public void ProFeatureAttribute_AllowsExplicitEnterpriseTier()
    {
        var attr = new ProFeatureAttribute(LicenseTier.Enterprise) { Reason = "監査ログ機能" };
        Assert.Equal(LicenseTier.Enterprise, attr.MinimumTier);
        Assert.Equal("監査ログ機能", attr.Reason);
    }
}
