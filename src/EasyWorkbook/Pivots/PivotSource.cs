using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Pivots;

/// <summary>Cells that a pivot table reads: a row of headers with data below.</summary>
internal sealed class PivotSource
{
    private readonly Range _range;

    private PivotSource(Range range)
    {
        _range = range;
        Fields = ReadHeaders(range);
    }

    /// <summary>Names of the columns. A repeated header gets a number, as in Excel.</summary>
    public IReadOnlyList<string> Fields { get; }

    /// <summary>Converts what the user gave as a source to the form kept in files.</summary>
    public static S.WorksheetSource Describe(Workbook workbook, object source)
    {
        var element = source switch
        {
            ListObject table when table.Range.Worksheet.Workbook == workbook => new S.WorksheetSource { Name = table.Name },
            Range range when range.Worksheet.Workbook == workbook => FromRange(range),
            string text => FromText(workbook, text),
            ListObject or Range => throw new ArgumentException("The source must be in the same workbook as the pivot table."),
            _ => throw new ArgumentException("The source must be a Range, a ListObject, an address such as \"Data!A1:D20\" or a name."),
        };
        _ = Open(workbook, element);
        return element;
    }

    /// <summary>Text of a source that <see cref="Describe"/> understands.</summary>
    public static string TextOf(S.WorksheetSource source) =>
        source.Name?.Value ?? $"{SheetName.Quote(source.Sheet?.Value ?? string.Empty)}!{source.Reference?.Value}";

    public static PivotSource Open(Workbook workbook, S.WorksheetSource source)
    {
        Range? range = null;
        if (source.Id is null)
        {
            range = source.Name?.Value is { } name
                ? TableRange(workbook, name) ?? workbook.Names.Find(name)?.TryGetRange()
                : RangeAddress.FromFormula(workbook, TextOf(source));
        }

        if (range is null)
        {
            throw new InvalidOperationException($"The source '{TextOf(source)}' of the pivot table was not found in the workbook.");
        }

        return new PivotSource(range);
    }

    /// <summary>Distinct values of a column in the order of rows. Formulas without results are left out.</summary>
    public IReadOnlyList<PivotValue> ValuesOf(string field)
    {
        var index = Fields.TakeWhile(name => !name.Equals(field, StringComparison.OrdinalIgnoreCase)).Count();
        if (index == Fields.Count)
        {
            return [];
        }

        var column = _range.Column + index;
        var area = _range.FirstArea with { Top = _range.Row + 1, Left = column, Right = column };
        var workbook = _range.Worksheet.Workbook;
        var result = new List<PivotValue>();
        var known = new HashSet<PivotValue>(PivotValue.Comparer);
        var filled = 0;
        foreach (var (_, _, cell) in _range.Worksheet.Data.CellsIn(area))
        {
            if (cell.IsEmpty)
            {
                continue;
            }

            filled++;
            if (cell.PlainValue is not { } content)
            {
                continue;
            }

            var date = content is double serial && workbook.StyleRegistry.IsDate(cell.Style) ? workbook.ToDate(serial) : null;
            var value = new PivotValue(content, date);
            if (known.Add(value))
            {
                result.Add(value);
            }
        }

        if (filled < area.RowCount)
        {
            result.Add(new PivotValue(Value: null));
        }

        return result;
    }

    private static S.WorksheetSource FromRange(Range range) => range.CellAreas.Length == 1
        ? new S.WorksheetSource { Reference = range.FirstArea.ToString(), Sheet = range.Worksheet.Name }
        : throw new ArgumentException("The source must be one block of cells.");

    private static S.WorksheetSource FromText(Workbook workbook, string text)
    {
        var address = text.TrimStart('=');
        return TableRange(workbook, address) is not null || workbook.Names.Find(address) is not null
            ? new S.WorksheetSource { Name = address }
            : FromRange(RangeAddress.FromText(workbook, address));
    }

    /// <summary>A table without its totals row.</summary>
    private static Range? TableRange(Workbook workbook, string name)
    {
        if (workbook.Worksheets.Select(sheet => sheet.ListObjects.Find(name)).FirstOrDefault(item => item is not null) is not { } table)
        {
            return null;
        }

        var range = table.Range;
        return table.ShowTotals ? new Range(range.Worksheet, [range.FirstArea with { Bottom = range.FirstArea.Bottom - 1 }]) : range;
    }

    private static List<string> ReadHeaders(Range range)
    {
        if (range.FirstArea.RowCount < 2)
        {
            throw new ArgumentException("The source of a pivot table needs a row of headers and at least one row of data.");
        }

        var names = new List<string>();
        foreach (var cell in range.Rows[1].Cells)
        {
            var header = cell.Text;
            if (string.IsNullOrWhiteSpace(header))
            {
                throw new ArgumentException($"The source of a pivot table needs a header in every column, but {cell.GetAddress(false, false)} is empty.");
            }

            var name = header;
            for (var number = 2; names.Contains(name, StringComparer.OrdinalIgnoreCase); number++)
            {
                name = header + number;
            }

            names.Add(name);
        }

        return names;
    }
}
