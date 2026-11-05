using NumDesTools.AI;
using NumDesTools.Scanner;

namespace NumDesTools.Tests;

public sealed class AiEntryPointSuspensionTests
{
    [Fact]
    public void TranslationFormula_ReturnsPauseMessageWithoutExcelHost()
    {
        var result = ExcelUdf.ChatTransfer(
            "fixture",
            new object[,]
            {
                { "English" },
            },
            "",
            ""
        );

        Assert.Equal(AiFeatureAvailability.DisabledMessage, result);
    }

    [Fact]
    public async Task OptionalReportSummary_DoesNotOpenWorkbookWhenSuspended()
    {
        var path = TestEnvironment.UniquePath("must-not-be-opened.xlsx");
        File.WriteAllText(path, "not an XLSX: paused AI must return before reading this fixture");

        await ReportGenerator.GenerateSummaryAsync(
            path,
            "fixture-not-a-credential",
            "invalid-endpoint"
        );

        Assert.Equal(
            "not an XLSX: paused AI must return before reading this fixture",
            File.ReadAllText(path)
        );
    }

    [Fact]
    public async Task OptionalIssueGrading_DoesNotEnumerateInputsWhenSuspended()
    {
        var result = await ValidationIssueAiGrader.GradeAsync(UnexpectedIssues(), "", "");

        Assert.Empty(result);
    }

    private static IEnumerable<ValidationIssue> UnexpectedIssues()
    {
        yield return FailOnRead();
    }

    private static ValidationIssue FailOnRead() =>
        throw new InvalidOperationException("Suspended AI must not enumerate issues.");
}
