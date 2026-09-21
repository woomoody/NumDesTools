using NumDesTools.Config;

namespace NumDesTools.Tests;

public class TypeSafeConfigTests
{
    [Fact]
    public void ApiKey_BeforeAppServicesInit_ReturnsEmpty()
    {
        Assert.Equal(string.Empty, TypeSafeConfig.ApiKey);
    }

    [Fact]
    public void Endpoint_BeforeAppServicesInit_ReturnsNull()
    {
        Assert.Null(TypeSafeConfig.Endpoint);
    }
}
