using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;

namespace EasyWorkbook.Storage;

internal readonly record struct SortKey(int Column, bool IsDescending);

/// <summary>Sorts rows of a range by cell values.</summary>
internal static class RowSorter
{
    public static void Sort(Worksheet sheet, CellArea area, IReadOnlyList<SortKey> keys, XlYesNoGuess header, bool matchCase)
    {
        var used = sheet.Data.Bounds()?.Intersect(area);
        if (used is null)
        {
            return;
        }

        var first = FirstDataRow(sheet, area, header);
        var rows = Enumerable.Range(first, Math.Max(0, used.Value.Bottom - first + 1))
            .Select(row => (Row: row, Values: keys.Select(key => ValueAt(sheet, row, key.Column)).ToArray()))
            .ToList();
        var comparer = matchCase ? StringComparer.CurrentCulture : StringComparer.CurrentCultureIgnoreCase;

        // OrderBy is stable, like sorting in Excel.
        var sorted = rows.Order(Comparer<(int Row, object?[] Values)>.Create((left, right) => Compare(left.Values, right.Values)));
        Arrange(sheet, area with { Top = first }, sorted.Select(item => item.Row).ToList());

        int Compare(object?[] left, object?[] right)
        {
            for (var index = 0; index < keys.Count; index++)
            {
                var result = CompareValues(left[index], right[index], keys[index].IsDescending, comparer);
                if (result != 0)
                {
                    return result;
                }
            }

            return 0;
        }
    }

    /// <summary>Replaces the contents of the area with the given rows of it, in that order. Rows left out are lost.</summary>
    public static void Arrange(Worksheet sheet, CellArea area, IReadOnlyList<int> rows)
    {
        var cells = rows.Select(row => sheet.Data.CellsIn(area with { Top = row, Bottom = row }).ToList()).ToList();
        sheet.Data.Remove(area);
        for (var index = 0; index < cells.Count; index++)
        {
            foreach (var (row, column, cell) in cells[index])
            {
                if (cell.Formula is { RawXml: null } formula)
                {
                    cell.Formula = formula.Offset(area.Top + index - row, 0);
                }

                sheet.Data.Set(area.Top + index, column, cell);
            }
        }

        sheet.Workbook.MarkChanged();
    }

    /// <summary>The first row under the header, or the first row of an area without one.</summary>
    public static int FirstDataRow(Worksheet sheet, CellArea area, XlYesNoGuess header) =>
        header == XlYesNoGuess.xlYes || (header == XlYesNoGuess.xlGuess && LooksLikeHeader(sheet, area)) ? area.Top + 1 : area.Top;

    private static object? ValueAt(Worksheet sheet, int row, int column) =>
        sheet.Data.Find(row, column) is not { } cell ? null
        : cell is { Value: null, Formula: not null }
            ? throw new InvalidOperationException(
                $"Cannot sort by {A1.CellName(row, column)}: Excel has not calculated its formula yet.")
            : cell.PlainValue;

    /// <summary>Numbers, then text, logical values and errors; empty cells are last in both orders.</summary>
    public static int CompareValues(object? left, object? right, bool descending, StringComparer comparer)
    {
        var (leftRank, rightRank) = (Rank(left), Rank(right));
        if (left is null || right is null)
        {
            return leftRank.CompareTo(rightRank);
        }

        var result = leftRank != rightRank ? leftRank.CompareTo(rightRank) : (left, right) switch
        {
            (double a, double b) => a.CompareTo(b),
            (string a, string b) => comparer.Compare(a, b),
            (bool a, bool b) => a.CompareTo(b),
            _ => 0,
        };
        return descending ? -result : result;
    }

    private static int Rank(object? value) => value switch
    {
        double => 0,
        string => 1,
        bool => 2,
        null => 4,
        _ => 3,
    };

    public static bool LooksLikeHeader(Worksheet sheet, CellArea area)
    {
        var columns = Enumerable.Range(area.Left, area.ColumnCount)
            .Select(column => (Top: sheet.Data.Find(area.Top, column)?.PlainValue, Next: sheet.Data.Find(area.Top + 1, column)?.PlainValue))
            .Where(item => item.Top is not null)
            .Take(CellArea.MaxColumn)
            .ToList();
        return columns.Count > 0 && columns.TrueForAll(item => item.Top is string) && columns.Exists(item => item.Next is not (null or string));
    }
}
