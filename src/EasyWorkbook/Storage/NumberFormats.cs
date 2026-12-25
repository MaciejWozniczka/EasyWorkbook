using System.Text.RegularExpressions;

namespace EasyWorkbook.Storage;

/// <summary>Built-in number format codes and date detection.</summary>
internal static partial class NumberFormats
{
    public const string General = "General";
    public const string Text = "@";
    public const uint ShortDateId = 14;
    public const uint DateTimeId = 22;
    public const uint DurationId = 46;
    public const uint FirstCustomId = 164;

    private static readonly Dictionary<uint, string> BuiltIn = new()
    {
        [0] = General,
        [1] = "0",
        [2] = "0.00",
        [3] = "#,##0",
        [4] = "#,##0.00",
        [5] = "$#,##0_);($#,##0)",
        [6] = "$#,##0_);[Red]($#,##0)",
        [7] = "$#,##0.00_);($#,##0.00)",
        [8] = "$#,##0.00_);[Red]($#,##0.00)",
        [9] = "0%",
        [10] = "0.00%",
        [11] = "0.00E+00",
        [12] = "# ?/?",
        [13] = "# ??/??",
        [14] = "m/d/yyyy",
        [15] = "d-mmm-yy",
        [16] = "d-mmm",
        [17] = "mmm-yy",
        [18] = "h:mm AM/PM",
        [19] = "h:mm:ss AM/PM",
        [20] = "h:mm",
        [21] = "h:mm:ss",
        [22] = "m/d/yyyy h:mm",
        [37] = "#,##0_);(#,##0)",
        [38] = "#,##0_);[Red](#,##0)",
        [39] = "#,##0.00_);(#,##0.00)",
        [40] = "#,##0.00_);[Red](#,##0.00)",
        [41] = "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
        [42] = "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
        [43] = "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
        [44] = "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
        [45] = "mm:ss",
        [46] = "[h]:mm:ss",
        [47] = "mm:ss.0",
        [48] = "##0.0E+0",
        [49] = "@",
    };

    private static readonly Dictionary<string, uint> Ids = BuiltIn.ToDictionary(pair => pair.Value, pair => pair.Key);

    public static string? BuiltInCode(uint id) => id is (>= 27 and <= 36) or (>= 50 and <= 58)
        ? BuiltIn[ShortDateId]
        : BuiltIn.GetValueOrDefault(id);

    public static uint? BuiltInId(string code) => Ids.TryGetValue(code, out var id) ? id : null;

    public static bool IsDate(string code)
    {
        if (code.Equals(General, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var visible = LiteralParts().Replace(code.Split(';')[0], string.Empty);
        return visible.IndexOfAny(['y', 'Y', 'm', 'M', 'd', 'D', 'h', 'H', 's', 'S']) >= 0;
    }

    /// <summary>
    /// Puts words such as <c>zł</c> in quotes, as Excel does when a format is typed. Files with unquoted words are
    /// reported as damaged.
    /// </summary>
    public static string QuoteText(string code) =>
        Words().Replace(code, match => match.Groups["word"].Success ? $"\"{match.Value}\"" : match.Value);

    /// <summary>A run of letters with any letter that is not a format code; quoted and escaped text is skipped.</summary>
    [GeneratedRegex(
        @"""[^""]*""|\\.|_.|\*.|\[[^\]]*\]|General|AM/PM|A/P|(?<=d)(?<word>T)(?=h)|(?<![\p{L}])(?!d+Th)(?<word>(?=\p{L}*[^\P{L}dmyhsegb])\p{L}+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex Words();

    /// <summary>Quoted text, escaped characters and brackets other than elapsed time such as <c>[h]</c>.</summary>
    [GeneratedRegex(@"""[^""]*""|\\.|_.|\*.|\[(?!h+\]|m+\]|s+\])[^\]]*\]|General", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex LiteralParts();
}
