using System.Reflection;
using NumDesTools.Scanner;
using Xunit;

namespace NumDesTools.Tests;

/// <summary>Tests inject authorization; never launch Scanner or read a real Git/user configuration.</summary>
public class ScannerNonInteractiveTests
{
    private static (int? ExitCode, string[] Arguments) Prepare(string[] args, Func<bool, bool> authorize,
        bool interactiveConsole = false)
    {
        var program = typeof(GitUserAuth).Assembly.GetType("NumDesTools.Scanner.Program")!;
        var method = program.GetMethod("PrepareInvocation", BindingFlags.Static | BindingFlags.NonPublic);
        Assert.NotNull(method);
        object?[] parameters = [args, interactiveConsole, authorize, null];
        var result = method.Invoke(null, parameters);
        return ((int?)result, (string[])parameters[3]!);
    }

    [Theory]
    [InlineData("--help")]
    [InlineData("-h")]
    [InlineData("--version")]
    public void HelpAndVersionReturnBeforeAuthorization(string option)
    {
        var called = false;
        var result = Prepare([option], _ => { called = true; return false; });
        Assert.Equal(0, result.ExitCode);
        Assert.False(called);
    }

    public static IEnumerable<object[]> InvalidArguments =>
    [
        new object[] { Array.Empty<string>() },
        new object[] { new[] { "--bogus" } },
        new object[] { new[] { "--write-activity" } },
        new object[] { new[] { "--merge-driver", "base", "ours" } },
        new object[] { new[] { "--conflict-gui", "ours" } },
        new object[] { new[] { "--build-index", "--version" } },
        new object[] { new[] { "--version", "--auto-resolve" } },
        new object[] { new[] { "--merge-driver-status", "--auto-resolve" } },
        new object[] { new[] { "--check-merge", "HEAD", "--max-history", "NaN" } },
        new object[] { new[] { "--item" } },
        new object[] { new[] { "--export-lua", "commit" } },
        new object[] { new[] { "--export-lua", "history", "0" } },
    ];

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void InteractiveAuthRequiresExplicitRequestAndConsole(bool console, bool expectedPrompt)
    {
        bool? prompted = null;
        var result = Prepare(["--build-index", "fixture-root", "--interactive"], allow =>
        {
            prompted = allow;
            return false;
        }, console);
        Assert.Equal(3, result.ExitCode);
        Assert.Equal(expectedPrompt, prompted);
    }

    [Fact]
    public void DefaultBatchInvocationCannotPromptAndForcesQuietAutoResolve()
    {
        bool? prompted = null;
        var result = Prepare(["--auto-resolve", "--non-interactive"], allow =>
        {
            prompted = allow;
            return true;
        }, true);
        Assert.Null(result.ExitCode);
        Assert.Equal(false, prompted);
        Assert.Contains("--quiet", result.Arguments);
        Assert.DoesNotContain("--non-interactive", result.Arguments);
    }

    [Fact]
    public void ExplicitGuiRetainsInteractiveAuthorization()
    {
        bool? prompted = null;
        var result = Prepare(["--conflict-gui", "ours.xlsx", "theirs.xlsx"], allow =>
        {
            prompted = allow;
            return false;
        });
        Assert.Equal(3, result.ExitCode);
        Assert.Equal(true, prompted);
    }

    [Theory]
    [InlineData("--search")]
    [InlineData("--conflict-manager-tui")]
    [InlineData("--conflict-manager")]
    public void ExplicitNonInteractiveRejectsUiCommandsBeforeAuthorization(string command)
    {
        var called = false;
        var result = Prepare([command, "--non-interactive"], _ => { called = true; return true; });
        Assert.Equal(2, result.ExitCode);
        Assert.False(called);
    }

    private static bool Authorize(bool allowInteractive, Func<bool> needsPassword,
        Func<string> prompt, Func<string, bool> validate)
    {
        var method = typeof(GitUserAuth).GetMethods(BindingFlags.NonPublic | BindingFlags.Static)
            .SingleOrDefault(m => m.Name == "EnsureAuthorized" && m.GetParameters().Length == 4);
        Assert.NotNull(method);
        return (bool)method.Invoke(null, [allowInteractive, needsPassword, prompt, validate])!;
    }

    [Fact]
    public void InsufficientNonInteractiveAuthorizationNeverOpensDialogOrValidatesPassword()
    {
        var prompts = 0;
        var validations = 0;
        Assert.False(Authorize(false, () => true,
            () => { prompts++; return "fixture"; }, _ => { validations++; return false; }));
        Assert.Equal(0, prompts);
        Assert.Equal(0, validations);
    }

    [Fact]
    public void AuthorizationLookupFailureIsDeniedWithoutPrompt()
    {
        Assert.False(Authorize(false, () => throw new IOException("fixture lookup failure"),
            () => throw new Exception("Dialog must not open"), _ => true));
    }

    [Theory]
    [InlineData("", false)]
    [InlineData("fixture-rejected", false)]
    [InlineData("fixture-accepted", true)]
    public void ExplicitInteractiveAuthorizationStillValidatesPassword(string input, bool expected)
    {
        var calls = 0;
        Assert.Equal(expected, Authorize(true, () => true, () => { calls++; return input; },
            password => password == "fixture-accepted"));
        Assert.Equal(1, calls);
    }

    [Fact]
    public void AlreadyAuthorizedPolicyDoesNotPrompt()
    {
        Assert.True(Authorize(false, () => false,
            () => throw new Exception("Dialog must not open"), _ => false));
    }

    [Theory]
    [MemberData(nameof(InvalidArguments))]
    public void InvalidArgumentsReturnBeforeAuthorization(string[] args)
    {
        var called = false;
        var result = Prepare(args, _ => { called = true; return false; });
        Assert.Equal(2, result.ExitCode);
        Assert.False(called);
    }
}
