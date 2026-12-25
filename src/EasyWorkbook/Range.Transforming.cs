using System.Globalization;
using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;

namespace EasyWorkbook;

public sealed partial class Range
{
    /// <summary>Removes rows that repeat a row above them.</summary>
    /// <param name="Columns">The column to compare, counting from 1 within the range.</param>
    /// <param name="Header">Tells whether the first row is a header that stays in place.</param>
    /// <inheritdoc cref="RemoveDuplicates(int[], XlYesNoGuess)" path="/returns|/remarks"/>
    public int RemoveDuplicates(int Columns, XlYesNoGuess Header = XlYesNoGuess.xlNo) => RemoveDuplicates([Columns], Header);

    /// <summary>Removes rows that repeat a row above them.</summary>
    /// <remarks>
    /// Values are compared as displayed and without case, as in Excel. The rows below move up within the range, and a
    /// table gets smaller. Cells under the range stay in place.
    /// </remarks>
    /// <param name="Columns">Columns to compare, counting from 1 within the range. All when omitted.</param>
    /// <param name="Header">Tells whether the first row is a header that stays in place.</param>
    /// <returns>Number of removed rows.</returns>
    public int RemoveDuplicates(int[]? Columns = null, XlYesNoGuess Header = XlYesNoGuess.xlNo)
    {
        RequireSingleArea();
        var area = FirstArea;
        if (Columns?.Any(column => column < 1 || column > area.ColumnCount) == true)
        {
            throw new ArgumentOutOfRangeException(nameof(Columns), $"Columns must be from 1 to {area.ColumnCount}.");
        }

        if (Worksheet.Data.Bounds()?.Intersect(area) is not { } used)
        {
            return 0;
        }

        // In a table the header and the totals are known.
        var table = Worksheet.ListObjects.FirstOrDefault(item => !item.IsEmpty && (item.Area == area || item.DataArea == area));
        area = table?.DataArea ?? area with { Top = RowSorter.FirstDataRow(Worksheet, area, Header) };
        var compared = Columns is { Length: > 0 }
            ? Columns.Select(column => area.Left + column - 1).ToArray()
            : Enumerable.Range(used.Left, used.ColumnCount).ToArray();
        var rows = Enumerable.Range(area.Top, Math.Max(0, Math.Min(used.Bottom, area.Bottom) - area.Top + 1)).ToList();
        var kept = rows.DistinctBy(row => new RowKey(compared.Select(column => TextOf(row, column)).ToArray())).ToList();
        var removed = rows.Count - kept.Count;
        if (removed == 0)
        {
            return 0;
        }

        RowSorter.Arrange(Worksheet, area, kept);
        if (table is not null)
        {
            new Range(Worksheet, [area with { Top = area.Bottom - removed + 1 }]).Delete(XlDeleteShiftDirection.xlShiftUp);
        }

        return removed;
    }

    /// <summary>Continues the cells of the range: copies formulas and extends series of numbers, dates and names.</summary>
    /// <param name="Destination">Cells to fill. They must include this range and extend it in one direction.</param>
    /// <param name="Type">How to continue.</param>
    public void AutoFill(Range Destination, XlAutoFillType Type = XlAutoFillType.xlFillDefault)
    {
        ArgumentNullException.ThrowIfNull(Destination);
        RequireSingleArea();
        Destination.RequireSingleArea();
        var (source, target) = (FirstArea, Destination.FirstArea);
        var isDown = target.Left == source.Left && target.Right == source.Right;
        if (Destination.Worksheet != Worksheet || !target.Contains(source)
            || !(isDown || (target.Top == source.Top && target.Bottom == source.Bottom)))
        {
            throw new ArgumentException("Destination must include the source range and extend it in one direction.", nameof(Destination));
        }

        var pasted = Type switch
        {
            XlAutoFillType.xlFillFormats => XlPasteType.xlPasteFormats,
            XlAutoFillType.xlFillValues => XlPasteType.xlPasteValues,
            _ => XlPasteType.xlPasteAll,
        };
        var length = isDown ? source.RowCount : source.ColumnCount;
        var (before, after) = isDown
            ? (source.Top - target.Top, target.Bottom - source.Bottom)
            : (source.Left - target.Left, target.Right - source.Right);
        var lines = Enumerable.Range(0, isDown ? source.ColumnCount : source.RowCount)
            .Select(line => FillSeries.Create(
                Worksheet.Workbook, Enumerable.Range(0, length).Select(index => CellAt(line, index)).ToList(), Type))
            .ToList();
        Repeat(length, after / length * length, 0);
        Repeat(length + (after / length * length), after % length, 0);
        Repeat(-(before / length * length), before / length * length, 0);
        Repeat(-before, before % length, length - (before % length));
        for (var line = 0; line < lines.Count; line++)
        {
            foreach (var index in Enumerable.Range(-before, before).Concat(Enumerable.Range(length, after)))
            {
                if (lines[line](index) is { } value)
                {
                    var (row, column) = Position(line, index);
                    Worksheet.CellAt(row, column).SetContent(value, null);
                }
            }
        }

        (int Row, int Column) Position(int line, int index) =>
            isDown ? (source.Top + index, source.Left + line) : (source.Top + line, source.Left + index);

        Cell? CellAt(int line, int index)
        {
            var (row, column) = Position(line, index);
            return Worksheet.Data.Find(row, column);
        }

        // Pastes copies of the source, or its part from the given position on, over the given positions.
        void Repeat(int index, int count, int from)
        {
            if (count == 0)
            {
                return;
            }

            var copied = Math.Min(count, length);
            PasteFrom(Part(from, copied), Part(index, count), pasted, transpose: false);
        }

        Range Part(int index, int count)
        {
            var (top, left) = Position(0, index);
            return new Range(Worksheet, [isDown
                ? source with { Top = top, Bottom = top + count - 1 }
                : source with { Left = left, Right = left + count - 1 }]);
        }
    }

    /// <summary>
    /// Divides texts of one column into several columns. Without delimiters it only converts texts to numbers and
    /// dates. Existing contents to the right are replaced.
    /// </summary>
    /// <remarks>Numbers and dates are read as in the current culture, unless the arguments say otherwise.</remarks>
    /// <param name="Destination">Top left cell of the result. By default, the first cell of the range.</param>
    /// <param name="DataType">Divides at delimiters or at fixed positions.</param>
    /// <param name="TextQualifier">Character around texts that contain delimiters.</param>
    /// <param name="ConsecutiveDelimiter">Treats several delimiters in a row as one.</param>
    /// <param name="Tab">Divides at tabs.</param>
    /// <param name="Semicolon">Divides at semicolons.</param>
    /// <param name="Comma">Divides at commas.</param>
    /// <param name="Space">Divides at spaces.</param>
    /// <param name="Other">Divides at the first character of <paramref name="OtherChar"/>.</param>
    /// <param name="OtherChar">Another delimiter.</param>
    /// <param name="FieldInfo">Formats of columns, for example <c>[(1, XlColumnDataType.xlTextFormat)]</c>. The number is the
    /// position of a column from 1 or, for fixed widths, of the character where a column starts, from 0.</param>
    /// <param name="DecimalSeparator">Decimal separator of the texts.</param>
    /// <param name="ThousandsSeparator">Thousands separator of the texts.</param>
    public void TextToColumns(
        Range? Destination = null,
        XlTextParsingType DataType = XlTextParsingType.xlDelimited,
        XlTextQualifier TextQualifier = XlTextQualifier.xlTextQualifierDoubleQuote,
        bool ConsecutiveDelimiter = false,
        bool Tab = false,
        bool Semicolon = false,
        bool Comma = false,
        bool Space = false,
        bool Other = false,
        string? OtherChar = null,
        IReadOnlyList<(int Column, XlColumnDataType Type)>? FieldInfo = null,
        string? DecimalSeparator = null,
        string? ThousandsSeparator = null)
    {
        RequireSingleArea();
        if (FirstArea.ColumnCount > 1)
        {
            throw new InvalidOperationException("Texts can be divided only in one column at a time.");
        }

        if (Other && string.IsNullOrEmpty(OtherChar))
        {
            throw new ArgumentException("OtherChar is required when Other is true.", nameof(OtherChar));
        }

        var delimiters = string.Concat(Tab ? "\t" : null, Semicolon ? ";" : null, Comma ? "," : null, Space ? " " : null, Other ? OtherChar![..1] : null);
        var splitter = new TextSplitter(
            DataType, delimiters, ConsecutiveDelimiter, TextQualifier, FieldInfo ?? [], new TextParser(DecimalSeparator, ThousandsSeparator));

        // Everything is read before writing, because the result usually covers the source.
        var lines = Worksheet.Data.CellsIn(FirstArea).Where(item => !item.Cell.IsEmpty)
            .Select(item => (item.Row, Fields: ReadValue(item.Row, item.Column, convertDates: true) switch
            {
                string text => splitter.Split(text),
                double number => splitter.Split(number),
                var value => [(value, false)],
            })).ToList();
        var target = Destination ?? this;
        foreach (var (row, fields) in lines)
        {
            for (var index = 0; index < fields.Count; index++)
            {
                var (value, isText) = fields[index];
                var cell = target.CellAt(row - Row, index);
                if (isText)
                {
                    cell.NumberFormat = NumberFormats.Text;
                }

                cell.WriteConstant(cell.Row, cell.Column, value, value is string text && LooksLikeFormula(text));
            }
        }

        target.Worksheet.Workbook.MarkChanged();
    }

    /// <summary>Texts of a row, equal when they differ only in case.</summary>
    private sealed class RowKey(string[] texts) : IEquatable<RowKey>
    {
        private readonly string[] _texts = texts;

        public bool Equals(RowKey? other) => other is not null && _texts.SequenceEqual(other._texts, StringComparer.OrdinalIgnoreCase);

        public override bool Equals(object? obj) => Equals(obj as RowKey);

        public override int GetHashCode() => _texts.Aggregate(0, (hash, text) => HashCode.Combine(hash, StringComparer.OrdinalIgnoreCase.GetHashCode(text)));
    }
}
