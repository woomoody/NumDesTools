using NumDesTools.Config;

namespace NumDesTools.Tests;

public class BreakReminderEligibilityTests
{
    [Theory]
    [InlineData("cent", true)]
    [InlineData("Cent", false)]
    [InlineData("cent ", false)]
    [InlineData("other", false)]
    [InlineData(null, false)]
    public void GitUserName_MustMatchCentExactly(string? gitUserName, bool expected)
    {
        Assert.Equal(expected, BreakReminderEligibility.IsEligibleGitUser(gitUserName));
    }
}
