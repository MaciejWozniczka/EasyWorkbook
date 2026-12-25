using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using EasyWorkbook.Storage;

namespace EasyWorkbook;

public sealed partial class Range
{
    /// <summary>
    /// Finds the first matching cell, or returns null. The search starts after the given cell and wraps around.
    /// </summary>
    /// <param name="What">Text or value to find. <c>*</c> and <c>?</c> are wildcards; <c>~*</c> finds an asterisk.</param>
    /// <param name="After">Cell after which to start. By default the first cell, which is then checked last.</param>
    /// <param name="LookIn">Searches formulas and constants, or displayed values.</param>
    /// <param name="LookAt">Matches part of the cell or all of it.</param>
    /// <param name="SearchOrder">Searches row by row or column by column.</param>
    /// <param name="SearchDirection">Searches forward or backward.</param>
    /// <param name="MatchCase">When true, case matters.</param>
    public Range? Find(
        object What,
        Range? After = null,
        XlFindLookIn LookIn = XlFindLookIn.xlFormulas,
        XlLookAt LookAt = XlLookAt.xlPart,
        XlSearchOrder SearchOrder = XlSearchOrder.xlByRows,
        XlSearchDirection SearchDirection = XlSearchDirection.xlNext,
        bool MatchCase = false)
    {
        ArgumentNullException.ThrowIfNull(What);
        var criteria = new FindCriteria(What, LookIn, LookAt, SearchOrder, SearchDirection, MatchCase);
        Application.LastFind = criteria;
        return Find(criteria, After);
    }

    /// <summary>Repeats the last <see cref="Find(object, Range, XlFindLookIn, XlLookAt, XlSearchOrder, XlSearchDirection, bool)"/>.</summary>
    /// <param name="After">Cell after which to continue.</param>
    public Range? FindNext(Range? After = null) => Find(LastFind, After);

    /// <summary>Same as <see cref="FindNext"/>, but searches backward.</summary>
    /// <param name="After">Cell before which to continue.</param>
    public Range? FindPrevious(Range? After = null) => Find(LastFind with { Direction = XlSearchDirection.xlPrevious }, After);

    /// <summary>Replaces text in constants and formulas and tells whether anything was found.</summary>
    /// <param name="What">Text to find, with the same wildcards as in Find.</param>
    /// <param name="Replacement">New text.</param>
    /// <param name="LookAt">Matches part of the cell or all of it.</param>
    /// <param name="MatchCase">When true, case matters.</param>
    public bool Replace(object What, object Replacement, XlLookAt LookAt = XlLookAt.xlPart, bool MatchCase = false)
    {
        ArgumentNullException.ThrowIfNull(What);
        ArgumentNullException.ThrowIfNull(Replacement);
        var pattern = new FindCriteria(What, XlFindLookIn.xlFormulas, LookAt, XlSearchOrder.xlByRows, XlSearchDirection.xlNext, MatchCase).ToRegex();
        var replacement = Convert.ToString(Replacement, CultureInfo.InvariantCulture)!;
        var isFound = false;
        foreach (var (row, column, cell) in CellAreas.SelectMany(Worksheet.Data.CellsIn).ToList())
        {
            var text = Content(cell);
            if (text is null || !pattern.IsMatch(text))
            {
                continue;
            }

            isFound = true;
            var result = pattern.Replace(text, _ => replacement);
            var isNumber = cell.Value is double && cell.Formula is null
                && double.TryParse(result, NumberStyles.Float, CultureInfo.InvariantCulture, out _);
            if (cell.Formula is { } formula && result is ['=', _, ..])
            {
                FormulaText.Check(result[1..]);
                cell.Value = null;
                cell.Formula = formula with { Text = result[1..] };
            }
            else
            {
                // Text stays text, even when it looks like a formula now.
                object? value = isNumber ? double.Parse(result, NumberStyles.Float, CultureInfo.InvariantCulture) : result.Length == 0 ? null : result;
                WriteConstant(row, column, value, isText: value is string && LooksLikeFormula(result));
            }
        }

        if (isFound)
        {
            Worksheet.Workbook.MarkChanged();
        }

        return isFound;
    }

    private FindCriteria LastFind => Application.LastFind ?? throw new InvalidOperationException("Call Find first.");

    private static string? Content(Cell cell) => cell.Formula is { } formula
        ? "=" + formula.Text
        : cell.PlainValue switch
        {
            null => null,
            XlCVError error => ErrorText.Format(error),
            bool flag => flag ? "TRUE" : "FALSE",
            var value => Convert.ToString(value, CultureInfo.InvariantCulture),
        };

    private Range? Find(FindCriteria criteria, Range? after)
    {
        var pattern = criteria.ToRegex();
        var byRows = criteria.Order == XlSearchOrder.xlByRows;
        var start = Position((after ?? this).Row, (after ?? this).Column);
        var isForward = criteria.Direction == XlSearchDirection.xlNext;

        (int, int)? nearest = null;
        (int, int)? wrapped = null;
        foreach (var (row, column, cell) in CellAreas.SelectMany(Worksheet.Data.CellsIn))
        {
            var position = Position(row, column);
            var isAhead = isForward ? position.CompareTo(start) > 0 : position.CompareTo(start) < 0;
            var best = isAhead ? nearest : wrapped;
            var isCloser = best is null || (isForward ? position.CompareTo(best.Value) < 0 : position.CompareTo(best.Value) > 0);
            if (!isCloser || !IsMatch(row, column, cell))
            {
                continue;
            }

            if (isAhead)
            {
                nearest = position;
            }
            else
            {
                wrapped = position;
            }
        }

        if ((nearest ?? wrapped) is not { } found)
        {
            return null;
        }

        return new Range(Worksheet, [byRows ? CellArea.Cell(found.Item1, found.Item2) : CellArea.Cell(found.Item2, found.Item1)]);

        (int, int) Position(int row, int column) => byRows ? (row, column) : (column, row);

        bool IsMatch(int row, int column, Cell cell)
        {
            var isCalculated = cell.Formula is null || cell.Value is not null;
            var text = criteria.LookIn == XlFindLookIn.xlFormulas ? Content(cell) : isCalculated ? TextOf(row, column) : null;
            return text is not null && pattern.IsMatch(text);
        }
    }
}

/// <summary>Settings of a search, remembered for <see cref="Range.FindNext"/>.</summary>
internal sealed record FindCriteria(
    object What, XlFindLookIn LookIn, XlLookAt LookAt, XlSearchOrder Order, XlSearchDirection Direction, bool MatchCase)
{
    public Regex ToRegex()
    {
        var text = Convert.ToString(What, LookIn == XlFindLookIn.xlValues ? CultureInfo.CurrentCulture : CultureInfo.InvariantCulture)!;
        var pattern = new StringBuilder(LookAt == XlLookAt.xlWhole ? "^" : string.Empty);
        for (var index = 0; index < text.Length; index++)
        {
            var character = text[index];
            var isEscaped = character == '~' && index + 1 < text.Length && text[index + 1] is '*' or '?' or '~';
            pattern.Append(character switch
            {
                _ when isEscaped => Regex.Escape(text[++index].ToString()),
                '*' => ".*",
                '?' => ".",
                _ => Regex.Escape(character.ToString()),
            });
        }

        pattern.Append(LookAt == XlLookAt.xlWhole ? "$" : string.Empty);

        // The non-backtracking engine keeps the time linear, whatever pattern a user types.
        var options = RegexOptions.Singleline | RegexOptions.CultureInvariant | RegexOptions.NonBacktracking;
        return new Regex(pattern.ToString(), MatchCase ? options : options | RegexOptions.IgnoreCase);
    }
}
