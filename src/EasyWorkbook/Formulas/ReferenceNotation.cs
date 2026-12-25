using System.Globalization;
using System.Text.RegularExpressions;
using EasyWorkbook.Addressing;

namespace EasyWorkbook.Formulas;

/// <summary>Reads and writes cell references in one notation.</summary>
internal abstract partial class ReferenceNotation
{
    public static ReferenceNotation A1 { get; } = new A1Notation();

    /// <summary>R1C1 notation; relative parts are measured from the given cell.</summary>
    public static ReferenceNotation R1C1(int row, int column) => new R1C1Notation(row, column);

    /// <summary>Matches a reference at the given position, or returns null.</summary>
    public (ReferencePoint First, ReferencePoint? Last, int Length)? Match(string text, int position)
    {
        var match = Pattern.Match(text, position);
        if (!match.Success)
        {
            return null;
        }

        var first = Parse(match, "1");
        var last = match.Groups["last"].Success ? Parse(match, "2") : (ReferencePoint?)null;
        if (last is null && (first.Row is null || first.Column is null))
        {
            // A single "C:C" or "R2" in R1C1 notation means the entire column or row.
            last = first;
        }

        return IsValid(first) && IsValid(last ?? first) ? (first, last, match.Length) : null;
    }

    public abstract string Format(ReferencePoint first, ReferencePoint? last);

    protected abstract Regex Pattern { get; }

    protected abstract ReferencePoint Parse(Match match, string side);

    private static bool IsValid(ReferencePoint point) =>
        point.Row is null or (>= 1 and <= CellArea.MaxRow) && point.Column is null or (>= 1 and <= CellArea.MaxColumn);

    private sealed partial class A1Notation : ReferenceNotation
    {
        protected override Regex Pattern => A1Pattern();

        public override string Format(ReferencePoint first, ReferencePoint? last) =>
            last is null ? Format(first) : $"{Format(first)}:{Format(last.Value)}";

        protected override ReferencePoint Parse(Match match, string side)
        {
            var row = match.Groups["r" + side].Value;
            var column = match.Groups["c" + side].Value;
            return new ReferencePoint(
                row.Length == 0 ? null : long.Parse(row.AsSpan(row[0] == '$' ? 1 : 0), CultureInfo.InvariantCulture),
                row.StartsWith('$'),
                column.Length == 0 ? null : ColumnNumber(column.AsSpan(column[0] == '$' ? 1 : 0)),
                column.StartsWith('$'));
        }

        private static long ColumnNumber(ReadOnlySpan<char> text) =>
            Addressing.A1.TryParseColumn(text, out var column) ? column : long.MaxValue;

        private static string Format(ReferencePoint point)
        {
            var column = point.Column is { } c
                ? (point.ColumnAbsolute ? "$" : string.Empty) + Addressing.A1.ColumnName((int)c)
                : string.Empty;
            var row = point.Row is { } r
                ? (point.RowAbsolute ? "$" : string.Empty) + r.ToString(CultureInfo.InvariantCulture)
                : string.Empty;
            return column + row;
        }

        [GeneratedRegex(
            @"\G(?:(?<c1>\$?[A-Za-z]{1,3})(?<r1>\$?[1-9]\d{0,6})(?<last>:(?<c2>\$?[A-Za-z]{1,3})(?<r2>\$?[1-9]\d{0,6}))?"
            + @"|(?<c1>\$?[A-Za-z]{1,3})(?<last>:(?<c2>\$?[A-Za-z]{1,3}))"
            + @"|(?<r1>\$?[1-9]\d{0,6})(?<last>:(?<r2>\$?[1-9]\d{0,6})))(?![\p{L}\p{N}_.(!$\\?\[])",
            RegexOptions.CultureInvariant)]
        private static partial Regex A1Pattern();
    }

    private sealed partial class R1C1Notation(int baseRow, int baseColumn) : ReferenceNotation
    {
        protected override Regex Pattern => R1C1Pattern();

        public override string Format(ReferencePoint first, ReferencePoint? last) =>
            last is null || (last == first && (first.Row is null || first.Column is null))
                ? Format(first)
                : $"{Format(first)}:{Format(last.Value)}";

        protected override ReferencePoint Parse(Match match, string side)
        {
            var (row, rowAbsolute) = Coordinate(match.Groups["r" + side], baseRow);
            var (column, columnAbsolute) = Coordinate(match.Groups["c" + side], baseColumn);
            return new ReferencePoint(row, rowAbsolute, column, columnAbsolute);
        }

        private static (long? Value, bool Absolute) Coordinate(Group group, int origin)
        {
            if (!group.Success)
            {
                return (null, false);
            }

            var text = group.ValueSpan[1..];
            if (text.IsEmpty)
            {
                return (origin, false);
            }

            return text[0] == '['
                ? (origin + long.Parse(text[1..^1], CultureInfo.InvariantCulture), false)
                : (long.Parse(text, CultureInfo.InvariantCulture), true);
        }

        private string Format(ReferencePoint point) =>
            Format('R', point.Row, point.RowAbsolute, baseRow) + Format('C', point.Column, point.ColumnAbsolute, baseColumn);

        private static string Format(char letter, long? value, bool absolute, int origin)
        {
            if (value is null)
            {
                return string.Empty;
            }

            if (absolute)
            {
                return FormattableString.Invariant($"{letter}{value}");
            }

            return value == origin ? letter.ToString() : FormattableString.Invariant($"{letter}[{value - origin}]");
        }

        [GeneratedRegex(
            @"\G(?:(?<r1>R(?:\[-?\d+\]|\d+)?)(?<c1>C(?:\[-?\d+\]|\d+)?)(?<last>:(?<r2>R(?:\[-?\d+\]|\d+)?)(?<c2>C(?:\[-?\d+\]|\d+)?))?"
            + @"|(?<r1>R(?:\[-?\d+\]|\d+)?)(?<last>:(?<r2>R(?:\[-?\d+\]|\d+)?))?"
            + @"|(?<c1>C(?:\[-?\d+\]|\d+)?)(?<last>:(?<c2>C(?:\[-?\d+\]|\d+)?))?)(?![\p{L}\p{N}_.(!\\?\[])",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
        private static partial Regex R1C1Pattern();
    }
}
