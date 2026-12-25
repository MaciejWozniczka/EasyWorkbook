using System.Globalization;

namespace EasyWorkbook.Addressing;

/// <summary>Converts between A1 text and cell coordinates.</summary>
internal static class A1
{
    public static string ColumnName(int column)
    {
        Span<char> buffer = stackalloc char[3];
        var position = buffer.Length;
        while (column > 0)
        {
            column--;
            buffer[--position] = (char)('A' + column % 26);
            column /= 26;
        }

        return new string(buffer[position..]);
    }

    public static int ParseColumn(string text) =>
        TryParseColumn(text, out var column)
            ? column
            : throw new ArgumentException($"'{text}' is not a column.");

    public static bool TryParseColumn(ReadOnlySpan<char> text, out int column)
    {
        column = 0;
        if (text.IsEmpty || text.Length > 3)
        {
            return false;
        }

        foreach (var character in text)
        {
            if (!char.IsAsciiLetter(character))
            {
                return false;
            }

            column = column * 26 + (char.ToUpperInvariant(character) - 'A' + 1);
        }

        return column <= CellArea.MaxColumn;
    }

    public static string CellName(int row, int column) =>
        ColumnName(column) + row.ToString(CultureInfo.InvariantCulture);

    /// <summary>Parses <c>B2</c>, <c>$B$2:C5</c>, <c>B:C</c> or <c>2:5</c>.</summary>
    public static bool TryParse(string text, out CellArea area)
    {
        area = default;
        var separator = text.IndexOf(':');
        if (separator < 0)
        {
            if (!TryParsePoint(text, out var row, out var column) || row is null || column is null)
            {
                return false;
            }

            area = CellArea.Cell(row.Value, column.Value);
            return true;
        }

        if (!TryParsePoint(text.AsSpan(0, separator), out var row1, out var column1)
            || !TryParsePoint(text.AsSpan(separator + 1), out var row2, out var column2)
            || row1 is null != row2 is null
            || column1 is null != column2 is null)
        {
            return false;
        }

        area = CellArea.FromCorners(row1 ?? 1, column1 ?? 1, row2 ?? CellArea.MaxRow, column2 ?? CellArea.MaxColumn);
        return true;
    }

    public static CellArea Parse(string text) =>
        TryParse(text, out var area) ? area : throw new ArgumentException($"'{text}' is not a cell reference.");

    public static string Format(CellArea area, bool rowAbsolute, bool columnAbsolute)
    {
        var row = rowAbsolute ? "$" : string.Empty;
        var column = columnAbsolute ? "$" : string.Empty;

        if (area.IsEntireRows)
        {
            return $"{row}{area.Top}:{row}{area.Bottom}";
        }

        if (area.IsEntireColumns)
        {
            return $"{column}{ColumnName(area.Left)}:{column}{ColumnName(area.Right)}";
        }

        var first = $"{column}{ColumnName(area.Left)}{row}{area.Top}";
        return area.CellCount == 1 ? first : $"{first}:{column}{ColumnName(area.Right)}{row}{area.Bottom}";
    }

    /// <summary>Parses one side of a reference; a missing row or column is returned as null.</summary>
    private static bool TryParsePoint(ReadOnlySpan<char> text, out int? row, out int? column)
    {
        row = null;
        column = null;

        var letters = SkipDollar(text);
        var letterCount = 0;
        while (letterCount < letters.Length && char.IsAsciiLetter(letters[letterCount]))
        {
            letterCount++;
        }

        if (letterCount > 0)
        {
            if (!TryParseColumn(letters[..letterCount], out var parsedColumn))
            {
                return false;
            }

            column = parsedColumn;
        }

        var digits = letterCount > 0 ? SkipDollar(letters[letterCount..]) : letters;
        if (digits.IsEmpty)
        {
            return column is not null && letters.Length == letterCount;
        }

        if (!int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var parsedRow)
            || parsedRow is < 1 or > CellArea.MaxRow)
        {
            return false;
        }

        row = parsedRow;
        return true;
    }

    private static ReadOnlySpan<char> SkipDollar(ReadOnlySpan<char> text) =>
        text.Length > 0 && text[0] == '$' ? text[1..] : text;
}
