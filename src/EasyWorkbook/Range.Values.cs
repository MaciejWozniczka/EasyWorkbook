using System.Globalization;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using EasyWorkbook.Storage;
using ExcelNumberFormat;

namespace EasyWorkbook;

public sealed partial class Range
{
    private const int MaxTextLength = 32_767;

    /// <summary>
    /// Contents of the range. For one cell: null, <see cref="double"/>, <see cref="string"/>, <see cref="bool"/>,
    /// <see cref="DateTime"/> for cells formatted as dates, or <see cref="XlCVError"/>. For more cells: a two-dimensional
    /// array indexed from 1. Assigning a single value fills the whole range; an array fills it cell by cell.
    /// </summary>
    /// <remarks>
    /// Text that starts with <c>=</c> becomes a formula and a leading apostrophe forces text, as in Excel. Other
    /// text is stored unchanged: "123" stays text and is not converted to a number.
    /// </remarks>
    /// <exception cref="InvalidOperationException">A formula has no result yet, because Excel has not calculated it.</exception>
    public object? Value
    {
        get => Read((row, column) => ReadValue(row, column, convertDates: true));
        set => Formula = value;
    }

    /// <summary>Same as <see cref="Value"/>, but dates are returned as numbers.</summary>
    public object? Value2
    {
        get => Read((row, column) => ReadValue(row, column, convertDates: false));
        set => Value = value;
    }

    /// <summary>
    /// Formula in A1 notation with English function names and commas, or the constant when there is no formula.
    /// A formula assigned to several cells is adjusted for each of them, as when it is copied.
    /// </summary>
    public object? Formula
    {
        get => Read((row, column) => ReadFormula(row, column, (text, _, _) => text));
        set => Write(value, value is Array
            ? (text, _, _) => text
            : (text, row, column) => FormulaText.Shift(text, row - Row, column - Column));
    }

    /// <summary>Formula in R1C1 notation, as produced by the macro recorder.</summary>
    public object? FormulaR1C1
    {
        get => Read((row, column) => ReadFormula(row, column, FormulaText.ToR1C1));
        set => Write(value, FormulaText.FromR1C1);
    }

    /// <summary>A single array formula for the whole range, as entered with Ctrl+Shift+Enter.</summary>
    public string? FormulaArray
    {
        get => Worksheet.Data.Find(Row, Column)?.Formula is { ArrayReference: not null } formula ? "=" + formula.Text : null;
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            RequireSingleArea();
            ClearContents();
            var text = value.TrimStart('=');
            FormulaText.Check(text);
            Worksheet.CellAt(Row, Column).SetContent(null, new CellFormula(text, FirstArea.ToString()));
            Worksheet.Workbook.MarkChanged();
        }
    }

    /// <summary>True when all cells have formulas, false when none has, and null when only some have.</summary>
    public bool? HasFormula
    {
        get
        {
            var formulas = CellAreas.Sum(area => Worksheet.Data.CellsIn(area).LongCount(item => item.Cell.Formula is not null));
            return formulas == 0 ? false : formulas == CellAreas.Sum(area => area.CellCount) ? true : null;
        }
    }

    /// <summary>
    /// The first cell as displayed, using its number format and the current culture. Unlike in Excel, a narrow
    /// column does not change the result to <c>###</c>.
    /// </summary>
    public string Text => TextOf(Row, Column);

    /// <summary>Removes contents and keeps formats.</summary>
    public void ClearContents()
    {
        foreach (var area in CellAreas)
        {
            foreach (var (row, column, cell) in Worksheet.Data.CellsIn(area).ToList())
            {
                cell.SetContent(null, null);
                if (cell.Style == 0)
                {
                    Worksheet.Data.Remove(CellArea.Cell(row, column));
                }
            }
        }

        Worksheet.Workbook.MarkChanged();
    }

    internal string TextOf(int row, int column)
    {
        var value = ReadValue(row, column, convertDates: false);
        var style = Worksheet.Data.Find(row, column)?.Style ?? 0;
        switch (value)
        {
            case null:
                return string.Empty;
            case bool flag:
                return flag ? "TRUE" : "FALSE";
            case XlCVError error:
                return ErrorText.Format(error);
            case double number when CultureFormatOf(style) is { } pattern && Worksheet.Workbook.ToDate(number) is { } date:
                return date.ToString(pattern, CultureInfo.CurrentCulture);
            default:
                var format = new NumberFormat(Worksheet.Workbook.StyleRegistry.NumberFormat(style));
                return format.IsValid
                    ? format.Format(value, CultureInfo.CurrentCulture, Worksheet.Workbook.Date1904)
                    : Convert.ToString(value, CultureInfo.CurrentCulture)!;
        }
    }

    /// <summary>Two built-in formats follow the regional settings, although their codes look like any other.</summary>
    private string? CultureFormatOf(uint style) => NumberFormats.BuiltInId(Worksheet.Workbook.StyleRegistry.NumberFormat(style)) switch
    {
        NumberFormats.ShortDateId => "d",
        NumberFormats.DateTimeId => "g",
        _ => null,
    };

    private void RequireSingleArea()
    {
        if (CellAreas.Length > 1)
        {
            throw new InvalidOperationException("This operation does not work on a range with several areas.");
        }
    }

    private object? Read(Func<int, int, object?> read)
    {
        var area = FirstArea;
        if (area.CellCount == 1)
        {
            return read(area.Top, area.Left);
        }

        var result = (object?[,])Array.CreateInstance(typeof(object), [area.RowCount, area.ColumnCount], [1, 1]);
        foreach (var (row, column, _) in Worksheet.Data.CellsIn(area))
        {
            result[row - area.Top + 1, column - area.Left + 1] = read(row, column);
        }

        return result;
    }

    /// <summary>Writes values and formulas; <paramref name="toA1"/> adapts formula text to the given cell.</summary>
    private void Write(object? value, Func<string, int, int, string> toA1)
    {
        if (value is Range source)
        {
            value = source.Value;
        }

        // Read before writing, because the source may overlap the target.
        var lastChecked = string.Empty;
        var read = value is Array array ? ArrayReader(array) : (_, _) => value;
        foreach (var area in CellAreas)
        {
            for (var row = area.Top; row <= area.Bottom; row++)
            {
                for (var column = area.Left; column <= area.Right; column++)
                {
                    var item = read(row - area.Top, column - area.Left);
                    if (item is string { Length: > 1 } text && text[0] == '=')
                    {
                        if (!ReferenceEquals(text, lastChecked))
                        {
                            FormulaText.Check(text[1..]);
                            lastChecked = text;
                        }

                        WriteCell(row, column, null, new CellFormula(TableReferences.ExpandThisRow(toA1(text[1..], row, column), () => TableAt(row, column))));
                    }
                    else
                    {
                        WriteConstant(row, column, item);
                    }
                }
            }
        }

        Worksheet.Workbook.MarkChanged();
    }

    /// <summary>Reads arrays with any lower bound; cells outside the array get #N/A, as in Excel.</summary>
    private static Func<int, int, object?> ArrayReader(Array array)
    {
        if (array.Rank > 2)
        {
            throw new ArgumentException("Only one- and two-dimensional arrays can be assigned to a range.");
        }

        var firstRow = array.Rank == 2 ? array.GetLowerBound(0) : 0;
        var rows = array.Rank == 2 ? array.GetLength(0) : int.MaxValue;
        var firstColumn = array.GetLowerBound(array.Rank - 1);
        var columns = array.GetLength(array.Rank - 1);
        return (row, column) => row >= rows || column >= columns ? XlCVError.xlErrNA
            : array.Rank == 2 ? array.GetValue(firstRow + row, firstColumn + column)
            : array.GetValue(firstColumn + column);
    }

    private object? ReadValue(int row, int column, bool convertDates)
    {
        var cell = Worksheet.Data.Find(row, column);
        if (cell is null)
        {
            return null;
        }

        if (cell is { Value: null, Formula: not null })
        {
            throw new InvalidOperationException(
                $"The formula in {Worksheet.Name}!{A1.CellName(row, column)} has no result yet. Excel calculates it when it opens the saved file.");
        }

        return convertDates && cell.Value is double number && Worksheet.Workbook.StyleRegistry.IsDate(cell.Style)
            ? Worksheet.Workbook.ToDate(number) ?? cell.Value
            : cell.PlainValue;
    }

    private void WriteConstant(int row, int column, object? value)
    {
        var styles = Worksheet.Workbook.StyleRegistry;
        var isForcedText = value is string { Length: > 0 } quoted && quoted[0] == '\'';
        var cell = WriteCell(row, column, isForcedText ? ((string)value!)[1..] : ToCellValue(value), null);
        if (cell is null)
        {
            return;
        }

        cell.Style = styles.WithTextPrefix(cell.Style, isForcedText);
        if (DateFormatFor(value) is { } format && styles.NumberFormat(cell.Style) == NumberFormats.General)
        {
            cell.Style = styles.WithNumberFormat(cell.Style, format);
        }
    }

    /// <summary>Writes contents; an empty cell without a format is not stored at all.</summary>
    private Cell? WriteCell(int row, int column, object? value, CellFormula? formula)
    {
        if (value is null && formula is null && Worksheet.Data.Find(row, column) is null)
        {
            return null;
        }

        var cell = Worksheet.CellAt(row, column);
        cell.SetContent(value, formula);
        return cell;
    }

    private string? TableAt(int row, int column) => Worksheet.ListObjects.At(row, column)?.Name;

    private object? ReadFormula(int row, int column, Func<string, int, int, string> convert)
    {
        var cell = Worksheet.Data.Find(row, column);
        return cell?.Formula is { } formula ? "=" + convert(formula.Text, row, column) : cell?.PlainValue;
    }

    private object? ToCellValue(object? value)
    {
        switch (value)
        {
            case null or DBNull:
                return null;
            case string text:
                return text.Length <= MaxTextLength
                    ? text
                    : throw new ArgumentException($"A cell can hold at most {MaxTextLength} characters.");
            case bool or XlCVError:
                return value;
            case char character:
                return character.ToString();
            case DateTime date:
                return Worksheet.Workbook.ToSerial(date);
            case DateOnly date:
                return Worksheet.Workbook.ToSerial(date.ToDateTime(TimeOnly.MinValue));
            case TimeOnly time:
                return time.ToTimeSpan().TotalDays;
            case TimeSpan duration:
                return duration.TotalDays;
            case byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal:
                var number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                return double.IsFinite(number)
                    ? number
                    : throw new ArgumentException("A cell cannot hold NaN or infinity.");
            default:
                throw new ArgumentException($"A cell cannot hold a value of type {value.GetType()}.");
        }
    }

    private static uint? DateFormatFor(object? value) => value switch
    {
        DateTime date => date.TimeOfDay == TimeSpan.Zero ? NumberFormats.ShortDateId : NumberFormats.DateTimeId,
        DateOnly => NumberFormats.ShortDateId,
        TimeOnly or TimeSpan => NumberFormats.DurationId,
        _ => null,
    };
}
