using System.Text.RegularExpressions;

namespace EasyWorkbook.Formulas;

/// <summary>
/// Functions added after Excel 2007 are stored in files with an <c>_xlfn.</c> prefix that users never see.
/// </summary>
internal static partial class FutureFunctions
{
    private const string Prefix = "_xlfn.";
    private const string WorksheetPrefix = "_xlfn._xlws.";

    /// <summary>Pattern of a single cell, with or without a sheet.</summary>
    private const string Cell = @"(?:(?:'(?:[^']|'')*'|[\p{L}\p{N}_.]+)!)?\$?[A-Za-z]{1,3}\$?[0-9]{1,7}";

    private static readonly HashSet<string> WorksheetNames = new(StringComparer.OrdinalIgnoreCase) { "FILTER", "SORT" };

    private static readonly HashSet<string> Names = new(StringComparer.OrdinalIgnoreCase)
    {
        "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST",
        "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL", "BYROW",
        "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST",
        "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COT", "COTH",
        "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP", "EXPAND", "EXPON.DIST", "F.DIST",
        "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS",
        "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT",
        "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA",
        "IFS", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOMITTED",
        "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST", "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS",
        "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV",
        "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK.EXC", "PERCENTRANK.INC",
        "PERMUTATIONA", "PHI", "PIVOTBY", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "QUERYSTRING", "RANDARRAY",
        "RANK.AVG", "RANK.EQ", "REDUCE", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH",
        "SEQUENCE", "SHEET", "SHEETS", "SKEW.P", "SORTBY", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T",
        "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT",
        "TOCOL", "TOROW", "UNICHAR", "UNICODE", "UNIQUE", "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE",
        "WEIBULL.DIST", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
    };

    public static bool Contains(string name) => Names.Contains(name) || WorksheetNames.Contains(name);

    public static string AddPrefixes(string formula)
    {
        var text = LambdaParameters.AddPrefixes(formula);
        return Token().Replace(text, match =>
        {
            if (match.Groups["spill"].Success)
            {
                return $"{Prefix}ANCHORARRAY({match.Groups["spill"].Value})";
            }

            var end = match.Index + match.Length;
            var name = end < text.Length && text[end] == '(' ? match.Groups["name"].Value : string.Empty;
            return WorksheetNames.Contains(name) ? WorksheetPrefix + name
                : Names.Contains(name) ? Prefix + name
                : match.Value;
        });
    }

    /// <summary>
    /// Returns the formula as users see it. A prefix that <see cref="AddPrefixes"/> would not restore stays visible, so
    /// that a formula with an unknown function is saved exactly as it was.
    /// </summary>
    public static string RemovePrefixes(string formula)
    {
        if (!formula.Contains("_xl", StringComparison.OrdinalIgnoreCase))
        {
            return formula;
        }

        var visible = StoredPrefix().Replace(formula, match => match.Groups["spill"].Success ? match.Groups["spill"].Value + "#"
            : match.Groups["optional"].Success ? $"[{match.Groups["optional"].Value}]"
            : match.Groups["prefix"].Success ? string.Empty
            : match.Value);
        return AddPrefixes(visible) == formula ? visible : formula;
    }

    /// <summary>Names, brackets and commas. Text in quotes, sheet names and structured references are one token each.</summary>
    [GeneratedRegex(
        @"(?<![\p{L}\p{N}_.])(?<spill>" + Cell + @")\#"
        + @"|(?<optional>\[[\p{L}_][\p{L}\p{N}_.]*\])"
        + @"|(?<other>""(?:[^""]|"""")*""|'(?:[^']|'')*'|\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*\])"
        + @"|(?<![\p{L}\p{N}_.])(?<name>[\p{L}_][\p{L}\p{N}_.]*)"
        + @"|[(),{}]",
        RegexOptions.CultureInvariant)]
    public static partial Regex Token();

    [GeneratedRegex(
        @"""(?:[^""]|"""")*""|_xlfn\.ANCHORARRAY\((?<spill>" + Cell + @")\)|_xlop\.(?<optional>[\p{L}\p{N}_.]+)|(?<prefix>_xlfn\.(?:_xlws\.)?|_xlpm\.)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex StoredPrefix();
}
