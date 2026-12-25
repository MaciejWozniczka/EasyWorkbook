using System.Data;
using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;

namespace EasyWorkbook;

public sealed partial class Range
{
    /// <summary>The first cell converted to a type, for example <c>GetValue&lt;int&gt;()</c>.</summary>
    /// <typeparam name="T">
    /// A number, text, <see cref="bool"/>, date, time, <see cref="Guid"/> or enumeration. An empty cell gives 0 as in
    /// VBA; use a nullable type, such as <c>int?</c>, to get null.
    /// </typeparam>
    /// <exception cref="FormatException">The cell holds a different kind of value.</exception>
    public T? GetValue<T>() => (T?)ConvertCell(ReadValue(Row, Column, convertDates: true), Row, Column, typeof(T));

    /// <summary>
    /// Writes objects from the first cell of the range down: one row for each object and one column for each public
    /// property. Texts, numbers and other simple values are written to a single column.
    /// </summary>
    /// <param name="Data">Objects to write. Their texts are never treated as formulas.</param>
    /// <param name="Headers">Writes names of the properties, or of their <c>DisplayName</c> attributes, in the first row.</param>
    /// <typeparam name="T">Type of the objects. Properties with <c>[Browsable(false)]</c> are skipped.</typeparam>
    /// <returns>The range with the data, ready for <see cref="ListObjects.Add"/>.</returns>
    public Range CopyFromCollection<T>(IEnumerable<T> Data, bool Headers = true)
    {
        ArgumentNullException.ThrowIfNull(Data);
        if (CellConverter.IsSimple(typeof(T)))
        {
            return WriteRows(null, Data.Select(item => new object?[] { item }));
        }

        var type = new RecordType(typeof(T));
        return WriteRows(Headers ? type.Headers : null, Data.Select(item => type.ValuesOf(item)));
    }

    /// <summary>Writes the remaining rows of a data reader from the first cell of the range down.</summary>
    /// <param name="Data">An open reader. It is left open.</param>
    /// <param name="Headers">Writes names of the columns in the first row. As in VBA, they are not written by default.</param>
    /// <returns>The range with the data.</returns>
    public Range CopyFromRecordset(IDataReader Data, bool Headers = false)
    {
        ArgumentNullException.ThrowIfNull(Data);
        return WriteRows(Headers ? Enumerable.Range(0, Data.FieldCount).Select(Data.GetName).ToArray() : null, Rows(Data));

        static IEnumerable<object?[]> Rows(IDataReader reader)
        {
            while (reader.Read())
            {
                var values = new object[reader.FieldCount];
                reader.GetValues(values);
                yield return values;
            }
        }
    }

    /// <summary>Writes a data table from the first cell of the range down.</summary>
    /// <param name="Data">Table to write.</param>
    /// <param name="Headers">Writes names of the columns in the first row. As in VBA, they are not written by default.</param>
    /// <returns>The range with the data.</returns>
    public Range CopyFromRecordset(DataTable Data, bool Headers = false)
    {
        ArgumentNullException.ThrowIfNull(Data);
        using var reader = Data.CreateDataReader();
        return CopyFromRecordset(reader, Headers);
    }

    /// <summary>
    /// Reads rows into objects. The first row of the range holds names of the columns, which are matched with properties
    /// by name, ignoring case and spaces. Blank rows and the totals row of a table are skipped.
    /// </summary>
    /// <typeparam name="T">
    /// A class or record. For a simple type, such as <see cref="string"/>, the cells are returned one by one, without
    /// skipping the first row.
    /// </typeparam>
    /// <exception cref="ArgumentException">No column matches a property.</exception>
    /// <exception cref="FormatException">A cell holds a different kind of value than the property.</exception>
    public List<T> ToCollection<T>()
    {
        if (CellConverter.IsSimple(typeof(T)))
        {
            return DataRows(hasHeaders: false)
                .SelectMany(line => line.Values.Select((value, column) => (T)ConvertCell(value, line.Row, Column + column, typeof(T))!))
                .ToList();
        }

        var row = 0;
        var read = new RecordType(typeof(T)).Reader(
            HeaderTexts(), (values, column, type) => ConvertCell(values[column], row, Column + column, type));
        var result = new List<T>();
        foreach (var line in DataRows(hasHeaders: true))
        {
            row = line.Row;
            result.Add((T)read(line.Values));
        }

        return result;
    }

    /// <summary>
    /// Reads rows into a data table. The first row of the range holds names of the columns. A column gets the type of its
    /// values when all of them have the same one.
    /// </summary>
    public DataTable ToDataTable()
    {
        var table = new DataTable(Worksheet.Name);
        var rows = DataRows(hasHeaders: true).Select(line => line.Values).ToList();
        var headers = HeaderTexts();
        for (var column = 0; column < headers.Length; column++)
        {
            var index = column;
            var types = rows.Select(row => row[index]?.GetType()).Where(type => type is not null).Distinct().Take(2).ToList();
            var name = headers[column].Length > 0 ? headers[column] : $"Column{column + 1}";
            var unique = name;
            for (var number = 2; table.Columns.Contains(unique); number++)
            {
                unique = name + number;
            }

            table.Columns.Add(unique, types.Count == 1 ? types[0]! : typeof(object));
        }

        foreach (var row in rows)
        {
            table.Rows.Add(row);
        }

        return table;
    }

    private Range WriteRows(string[]? headers, IEnumerable<object?[]> rows)
    {
        var (row, right) = (Row, Column);
        foreach (var values in headers is null ? rows : rows.Prepend(headers))
        {
            var line = CellArea.FromCorners(row, Column, row, (long)Column + values.Length - 1);
            for (var index = 0; index < values.Length; index++)
            {
                // Data often comes from outside, so its text must never become a formula.
                WriteConstant(row, Column + index, values[index], isText: values[index] is string { Length: > 0 } text && text[0] is '=' or '\'');
            }

            right = Math.Max(right, line.Right);
            row++;
        }

        Worksheet.Workbook.MarkChanged();
        return new Range(Worksheet, [new CellArea(Row, Column, Math.Max(Row, row - 1), right)]);
    }

    private string[] HeaderTexts()
    {
        RequireSingleArea();
        var area = DataArea;
        return Enumerable.Range(area.Left, area.ColumnCount).Select(column => TextOf(area.Top, column).Trim()).ToArray();
    }

    /// <summary>The part of the range that can hold data, so that whole columns can be read quickly.</summary>
    private CellArea DataArea => Worksheet.Data.Bounds() is { } bounds && FirstArea.Intersect(bounds with { Top = 1, Left = 1 }) is { } area
        ? area
        : FirstArea with { Bottom = FirstArea.Top, Right = FirstArea.Left };

    /// <summary>Values of the rows that are not blank.</summary>
    private IEnumerable<(int Row, object?[] Values)> DataRows(bool hasHeaders)
    {
        RequireSingleArea();
        var area = DataArea;
        var totals = Worksheet.ListObjects.At(area.Top, area.Left) is { ShowTotals: true } table ? table.Area.Bottom : 0;
        foreach (var group in Worksheet.Data.CellsIn(area with { Top = area.Top + (hasHeaders ? 1 : 0) }).GroupBy(item => item.Row))
        {
            if (group.Key == totals)
            {
                continue;
            }

            var values = new object?[area.ColumnCount];
            foreach (var (row, column, _) in group)
            {
                values[column - area.Left] = ReadValue(row, column, convertDates: true);
            }

            if (Array.Exists(values, value => value is not null))
            {
                yield return (group.Key, values);
            }
        }
    }

    private object? ConvertCell(object? value, int row, int column, Type type)
    {
        try
        {
            return CellConverter.Convert(value, type, Worksheet.Workbook);
        }
        catch (FormatException exception)
        {
            throw new FormatException($"{Worksheet.Name}!{A1.CellName(row, column)}: {exception.Message}", exception);
        }
    }
}
