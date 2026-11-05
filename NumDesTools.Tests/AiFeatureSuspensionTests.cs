using NumDesTools.AI;

namespace NumDesTools.Tests;

public sealed class AiFeatureSuspensionTests
{
    private const string DisabledMessage =
        "AI 功能已暂停：LiteLLM 服务当前不可用，恢复前不会发送模型请求。";

    [Fact]
    public void StructuredJudge_IsDisabledWithoutReadingUserConfiguration()
    {
        Assert.False(NumDesTools.Config.TypeSafeConfig.Enabled);
    }

    [Fact]
    public void Ribbon_DoesNotExposeSuspendedAiButtons()
    {
        var ribbon = System.Xml.Linq.XDocument.Load(
            TestPaths.RepositoryFile("NumDesTools", "RibbonUI.xml")
        );

        Assert.DoesNotContain(
            ribbon.Descendants(),
            element => (string?)element.Attribute("id") is "ShowAI" or "ShowAIAgent"
        );
    }

    [Theory]
    [InlineData("completion")]
    [InlineData("stream")]
    [InlineData("models")]
    [InlineData("judge")]
    public async Task SuspendedClient_RejectsBeforeCredentialsOrNetwork(string operation)
    {
        var client = new LiteLlmClient();
        // 空端点/空 key：停用判断必须先于参数验证、配置读取和 HTTP 请求。
        Func<Task> call = operation switch
        {
            "completion" => async () => await client.CallAsync("fixture", "", "", "", ""),
            "stream" => () =>
                client.CallStreamAsync(
                    "fixture",
                    [],
                    "",
                    "",
                    _ => throw new Exception("Unexpected chunk")
                ),
            "models" => async () => await client.FetchModelsAsync("", ""),
            "judge" => async () => await TypeSafeClient.EvaluateAsync(new(), "", ""),
            _ => throw new ArgumentOutOfRangeException(nameof(operation)),
        };

        var error = await Assert.ThrowsAsync<InvalidOperationException>(call);

        Assert.Equal(DisabledMessage, error.Message);
    }
}
