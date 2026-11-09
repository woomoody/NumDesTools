namespace NumDesTools.Activity;

/// <summary>Shared rules location for validation and rule updates; no filesystem access.</summary>
internal static class ActivityRulesPath
{
    internal const string OverrideVariable = "NUMDESTOOLS_ACTIVITY_RULES_PATH";

    internal static string Resolve() =>
        Environment.GetEnvironmentVariable(OverrideVariable) is { Length: > 0 } path
            ? path
            : Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "NumDesTools",
                "Config",
                "ActivityTableRules.json"
            );
}
