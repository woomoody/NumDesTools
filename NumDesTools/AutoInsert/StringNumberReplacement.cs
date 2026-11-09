using System.Text;
using System.Text.RegularExpressions;

namespace NumDesTools.AutoInsert;

/// <summary>Stable numeric-match replacement; the caller handles digit-bearing culture signs.</summary>
internal static class StringNumberReplacement
{
    private static readonly Regex Numbers = new(@"\d+", RegexOptions.Compiled);

    internal static string Replace(string str, List<(int, int)> digit, int addValue)
    {
        var matches = Numbers.Matches(str);
        StringBuilder? result = null;
        HashSet<int>? selected = null;
        var copied = 0;
        var matchCount = 0;
        var digitCount = 0;
        foreach (Match match in matches)
        {
            // Parse at the original point: an early ^error^ must not parse/overflow later runs.
            var num = long.Parse(match.Value);
            ArgumentNullException.ThrowIfNull(digit, "source");
            if (matchCount == 0 && digit.Count > 1)
                selected = digit.Select(rule => rule.Item1).ToHashSet();

            var replace =
                selected?.Contains(matchCount + 1)
                ?? (digit.Count == 1 && digit[0].Item1 == matchCount + 1);
            long newNum;
            if (replace)
            {
                // Membership is by position, but magnitude follows the ORIGINAL rule-list
                // order (including duplicates/unsorted rules), not the matching rule's value.
                var addDigit = (long)Math.Pow(10, digit[digitCount].Item2 - 1) * addValue;
                newNum = num + addDigit;
                digitCount++;
            }
            else if (digit is [{ Item1: 0 } _])
            {
                if (digit[0].Item2 > 1000)
                    return "^error^";
                var addDigit = Math.Abs((long)Math.Pow(10, digit[0].Item2 - 1) * addValue);
                if (addDigit > (num + 1) * 100)
                    return "^error^";
                newNum = num + addDigit;
                replace = true;
            }
            else
            {
                newNum = num;
            }

            if (replace)
            {
                result ??= new StringBuilder(str.Length);
                result.Append(str, copied, match.Index - copied).Append(newNum);
                copied = match.Index + match.Length;
            }
            matchCount++;
        }
        return result == null ? str : result.Append(str, copied, str.Length - copied).ToString();
    }
}
