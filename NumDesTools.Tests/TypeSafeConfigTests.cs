using NumDesTools.Config;

namespace NumDesTools.Tests;

public class TypeSafeConfigTests
{
    [Fact]
    public void ApiKey_BeforeAppServicesInit_ReadsSharedConfigWithoutThrowing()
    {
        var exception = Record.Exception(() => _ = TypeSafeConfig.ApiKey);

        Assert.Null(exception);
    }

    [Fact]
    public void Endpoint_BeforeAppServicesInit_ReadsSharedConfigWithoutThrowing()
    {
        var exception = Record.Exception(() => _ = TypeSafeConfig.Endpoint);

        Assert.Null(exception);
    }
}
