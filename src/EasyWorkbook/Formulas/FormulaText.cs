using System.Text;
using System.Text.RegularExpressions;
using EasyWorkbook.Addressing;

namespace EasyWorkbook.Formulas;

/// <summary>
/// The single place that finds references inside formula text. Everything that rewrites formulas (copying,
/// inserting rows, renaming sheets, R1C1 conversion) goes through <see cref="Rewrite"/>.
/// </summary>
internal static partial class FormulaText
{
    private const string BrokenReference = "#REF!";

    /// <summary>Replaces every reference with the result of <paramref name="map"/>; null becomes <c>#REF!</c>.</summary>
    public static string Rewrite(
        string formula,
        Func<FormulaReference, FormulaReference?> map,
        ReferenceNotation? from = null,
        ReferenceNotation? to = null)
    {
        from ??= ReferenceNotation.A1;
        to ??= ReferenceNotation.A1;

        var result = new StringBuilder(formula.Length + 16);
        var position = 0;
        while (position < formula.Length)
        {
            var literal = Literal().Match(formula, position);
            if (literal.Success)
            {
                result.Append(literal.ValueSpan);
                position += literal.Length;
                continue;
            }

            var prefix = SheetPrefix().Match(formula, position);
            var start = position + prefix.Length;
            var match = from.Match(formula, start);
            if (prefix.Success || match is not null)
            {
                var reference = new FormulaReference(
                    prefix.Groups["book"].Success ? prefix.Groups["book"].Value : null,
                    prefix.Success ? Unquote(prefix.Groups["sheet"].Value) : null,
                    match?.First,
                    match?.Last);
                Append(result, map(reference), to);
                position = start + (match?.Length ?? 0);
                continue;
            }

            var word = Word().Match(formula, position);
            var length = Math.Max(1, word.Length);
            result.Append(formula, position, length);
            position += length;
        }

        return result.ToString();
    }

    /// <summary>Adjusts relative references as if the formula was copied by the given distance.</summary>
    public static string Shift(string formula, int rows, int columns) =>
        rows == 0 && columns == 0 ? formula : Rewrite(formula, reference => reference.Shift(rows, columns));

    public static string ToR1C1(string formula, int row, int column) =>
        Rewrite(formula, reference => reference, ReferenceNotation.A1, ReferenceNotation.R1C1(row, column));

    public static string FromR1C1(string formula, int row, int column) =>
        Rewrite(formula, reference => reference, ReferenceNotation.R1C1(row, column), ReferenceNotation.A1);

    private static void Append(StringBuilder result, FormulaReference? reference, ReferenceNotation notation)
    {
        if (reference is null)
        {
            result.Append(BrokenReference);
            return;
        }

        if (reference.Sheet is not null)
        {
            result.Append(QualifiedSheet(reference.Workbook, reference.Sheet)).Append('!');
        }

        if (reference.First is { } first)
        {
            result.Append(notation.Format(first, reference.Last));
        }
    }

    private static string QualifiedSheet(string? workbook, string sheet)
    {
        // "Jan:Mar" is a 3-D reference: the pair shares one pair of quotes.
        var needsQuotes = sheet.Split(':').Any(name => SheetName.Quote(name) != name)
            || (workbook is not null && !PlainWorkbook().IsMatch(workbook));
        return needsQuotes ? $"'{workbook}{sheet.Replace("'", "''")}'" : workbook + sheet;
    }

    private static string Unquote(string sheet) => sheet.Replace("''", "'");

    /// <summary>Text in quotes, error values and structured references, none of which contain cell references.</summary>
    [GeneratedRegex(
        @"\G(?:""(?:[^""]|"""")*""|#(?:REF!|N/A|NAME\?|VALUE!|DIV/0!|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA)"
        + @"|\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*\](?![\p{L}\p{N}_.]+!))",
        RegexOptions.CultureInvariant)]
    private static partial Regex Literal();

    [GeneratedRegex(
        @"\G(?:'(?<book>[^'\[\]]*\[[^\]]+\])?(?<sheet>(?:[^'\[\]]|'')*)'"
        + @"|(?<book>\[[^\]]+\])?(?<sheet>[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?))!",
        RegexOptions.CultureInvariant)]
    private static partial Regex SheetPrefix();

    [GeneratedRegex(@"^\[[\p{L}\p{N}_.]+\]$")]
    private static partial Regex PlainWorkbook();

    [GeneratedRegex(@"\G(?:[\p{L}_\\][\p{L}\p{N}_.\\?]*|\d+(?:\.\d*)?(?:[eE][+-]?\d+)?)", RegexOptions.CultureInvariant)]
    private static partial Regex Word();
}
