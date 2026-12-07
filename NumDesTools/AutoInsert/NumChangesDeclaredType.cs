using System.Globalization;

namespace NumDesTools.AutoInsert;

// Type spellings/default syntax match ExcelToLua.ExcelReader.ReadSheetFields/ParseType.
// Other declarations (including number arrays and unknown/absent schema) deliberately
// retain the legacy conversion until their spreadsheet-cell contract is established.
internal static class NumChangesDeclaredType
{
    internal static string BaseType(object declaration) =>
        (declaration?.ToString() ?? "").Split('=', 2)[0].Trim().ToLowerInvariant();

    internal static bool IsText(string type) => type is "string" or "string[]";

    internal static bool IsNumber(string type) =>
        type is "int" or "int64" or "long" or "float" or "double" or "number" or "luanumber";

    // Excel's decimal precision is 15 significant digits. Compare the value to a
    // 15-digit round trip, not to the in-memory binary approximation (0.1 is valid).
    // An existing binary double has no original decimal literal to compare. Still
    // enforce the range/finite checks for it; other input retains the literal check.
    // Non-numeric input keeps the writer's pre-existing string behavior.
    internal static bool LosesExcelPrecision(string input, double number, bool existingDouble)
    {
        // Microsoft Excel's documented literal-number bounds (formula limits differ).
        const double max = 9.99999999999999E307;
        const double min = 2.2251E-308;
        var magnitude = Math.Abs(number);
        if (!double.IsFinite(number) || magnitude > max || (magnitude != 0 && magnitude < min)) return true;
        if (existingDouble) return false;
        var culture = CultureInfo.CurrentCulture;
        return !TryCanonical(input, culture, out var left)
            || !TryCanonical(number.ToString("G15", culture), culture, out var right)
            || left != right;
    }

    private static bool TryCanonical(string value, CultureInfo culture, out string canonical)
    {
        canonical = "";
        var format = culture.NumberFormat;
        var text = value.Trim();
        var negative = false;
        if (text.StartsWith(format.NegativeSign, StringComparison.Ordinal))
        {
            negative = true;
            text = text[format.NegativeSign.Length..];
        }
        else if (text.StartsWith(format.PositiveSign, StringComparison.Ordinal))
            text = text[format.PositiveSign.Length..];
        var exponentAt = text.IndexOfAny(['e', 'E']);
        long exponent = 0;
        if (exponentAt >= 0)
        {
            if (!long.TryParse(text[(exponentAt + 1)..], NumberStyles.AllowLeadingSign, culture, out exponent)) return false;
            text = text[..exponentAt];
        }
        if (!string.IsNullOrEmpty(format.NumberGroupSeparator))
            text = text.Replace(format.NumberGroupSeparator, "", StringComparison.Ordinal);
        var point = text.IndexOf(format.NumberDecimalSeparator, StringComparison.Ordinal);
        if (point >= 0)
        {
            var fractional = text.Length - point - format.NumberDecimalSeparator.Length;
            if (exponent < long.MinValue + fractional) return false;
            exponent -= fractional;
            text = text.Remove(point, format.NumberDecimalSeparator.Length);
        }
        if (text.Length == 0 || text.Any(c => c < '0' || c > '9')) return false;
        text = text.TrimStart('0');
        if (text.Length == 0) { canonical = "0"; return true; }
        var end = text.Length;
        while (end > 0 && text[end - 1] == '0') end--;
        var zeros = text.Length - end;
        if (exponent > long.MaxValue - zeros) return false;
        exponent += zeros;
        canonical = (negative ? "-" : "") + text[..end] + "e" + exponent.ToString(CultureInfo.InvariantCulture);
        return true;
    }
}
