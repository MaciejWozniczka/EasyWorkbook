using System.Collections;
using System.Globalization;
using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Creates filter criteria and hides the rows that do not meet them.</summary>
internal static class RowFilter
{
    /// <summary>Longer operators come first, because the shorter ones are their beginnings.</summary>
    private static readonly (string Text, S.FilterOperatorValues Value)[] Operators =
    [
        ("<>", S.FilterOperatorValues.NotEqual),
        (">=", S.FilterOperatorValues.GreaterThanOrEqual),
        ("<=", S.FilterOperatorValues.LessThanOrEqual),
        (">", S.FilterOperatorValues.GreaterThan),
        ("<", S.FilterOperatorValues.LessThan),
        ("=", S.FilterOperatorValues.Equal),
    ];

    public static OpenXmlElement CreateCriteria(
        Worksheet sheet, CellArea area, int field, XlAutoFilterOperator combination, object criteria1, object? criteria2)
    {
        switch (combination)
        {
            case XlAutoFilterOperator.xlTop10Items or XlAutoFilterOperator.xlBottom10Items
                or XlAutoFilterOperator.xlTop10Percent or XlAutoFilterOperator.xlBottom10Percent:
                return CreateTop10(sheet, area, field, combination, Convert.ToDouble(criteria1, CultureInfo.InvariantCulture));
            case XlAutoFilterOperator.xlFilterValues:
                var values = criteria1 is string or not IEnumerable ? new[] { criteria1 } : (IEnumerable)criteria1;
                return CreateList(values.Cast<object>().Select(value => Parse(sheet, value).Value));
            case XlAutoFilterOperator.xlAnd or XlAutoFilterOperator.xlOr:
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(combination));
        }

        var first = Parse(sheet, criteria1);
        if (criteria2 is null && first.Operator == S.FilterOperatorValues.Equal && first.Value.IndexOfAny(['*', '?', '~']) < 0)
        {
            return CreateList([first.Value]);
        }

        var filters = new S.CustomFilters(ToFilter(first)) { And = criteria2 is not null && combination == XlAutoFilterOperator.xlAnd ? true : null };
        if (criteria2 is not null)
        {
            filters.Append(ToFilter(Parse(sheet, criteria2)));
        }

        return filters;
    }

    public static void Apply(Worksheet sheet, CellArea area, S.AutoFilter filter)
    {
        var columns = filter.Elements<S.FilterColumn>().Where(column => column.HasChildren)
            .Select(column => (Column: area.Left + (int)column.ColumnId!.Value, IsMatch: CreateTest(sheet, column.FirstChild!)))
            .ToList();
        for (var row = area.Top + 1; row <= area.Bottom; row++)
        {
            var isVisible = columns.TrueForAll(item => item.IsMatch(row, item.Column));
            if (!isVisible || sheet.Data.FindRow(row) is not null)
            {
                sheet.Data.GetOrAddRow(row).Hidden = !isVisible;
            }
        }
    }

    private static S.Filters CreateList(IEnumerable<string> values)
    {
        var filters = new S.Filters();
        foreach (var value in values)
        {
            if (value.Length == 0)
            {
                filters.Blank = true;
            }
            else
            {
                filters.Append(new S.Filter { Val = value });
            }
        }

        return filters;
    }

    private static S.Top10 CreateTop10(Worksheet sheet, CellArea area, int field, XlAutoFilterOperator kind, double count)
    {
        var isTop = kind is XlAutoFilterOperator.xlTop10Items or XlAutoFilterOperator.xlTop10Percent;
        var isPercent = kind is XlAutoFilterOperator.xlTop10Percent or XlAutoFilterOperator.xlBottom10Percent;
        if (count is not (>= 1 and <= 500))
        {
            throw new ArgumentException("The number of items must be from 1 to 500.");
        }

        var column = area.Left + field - 1;
        var numbers = sheet.Data.CellsIn(new CellArea(area.Top + 1, column, area.Bottom, column))
            .Select(item => ValueOf(sheet, item.Row, column))
            .OfType<double>()
            .Order()
            .ToList();
        var items = Math.Clamp((int)(isPercent ? numbers.Count * count / 100 : count), 1, Math.Max(1, numbers.Count));
        return new S.Top10
        {
            Top = isTop,
            Percent = isPercent ? true : null,
            Val = count,
            FilterValue = numbers.Count == 0 ? 0 : isTop ? numbers[^items] : numbers[items - 1],
        };
    }

    private static S.CustomFilter ToFilter((S.FilterOperatorValues Operator, string Value) criterion) => new()
    {
        Operator = criterion.Operator == S.FilterOperatorValues.Equal ? null : criterion.Operator,

        // Excel stores "not empty" as "not equal to a space".
        Val = criterion.Value.Length == 0 ? " " : criterion.Value,
    };

    private static (S.FilterOperatorValues Operator, string Value) Parse(Worksheet sheet, object criterion)
    {
        if (criterion is not string text)
        {
            var value = criterion is DateTime date ? sheet.Workbook.ToSerial(date) : criterion;
            return (S.FilterOperatorValues.Equal, value is bool flag ? (flag ? "TRUE" : "FALSE") : Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        foreach (var (prefix, value) in Operators)
        {
            if (text.StartsWith(prefix, StringComparison.Ordinal))
            {
                return (value, text[prefix.Length..]);
            }
        }

        return (S.FilterOperatorValues.Equal, text);
    }

    private static Func<int, int, bool> CreateTest(Worksheet sheet, OpenXmlElement criteria)
    {
        switch (criteria)
        {
            case S.Filters filters when filters.Elements<S.DateGroupItem>().FirstOrDefault() is null:
                var values = filters.Elements<S.Filter>().Select(item => item.Val!.Value!).ToHashSet(StringComparer.CurrentCultureIgnoreCase);
                var numbers = values.Select(ToNumber).OfType<double>().ToHashSet();
                var allowsBlank = filters.Blank?.Value ?? false;
                return (row, column) => ValueOf(sheet, row, column) switch
                {
                    null => allowsBlank,
                    double number when numbers.Contains(number) => true,
                    _ => values.Contains(TextOf(sheet, row, column)),
                };
            case S.CustomFilters custom:
                var tests = custom.Elements<S.CustomFilter>().Select(item => CreateTest(sheet, item)).ToList();
                return custom.And?.Value == true
                    ? (row, column) => tests.TrueForAll(test => test(row, column))
                    : (row, column) => tests.Exists(test => test(row, column));
            case S.Top10 top10:
                var (limit, isTop) = (top10.FilterValue?.Value ?? 0, top10.Top?.Value ?? true);
                return (row, column) => ValueOf(sheet, row, column) is double number && (isTop ? number >= limit : number <= limit);
            default:
                // Filters by color, icon or period cannot be evaluated here, so they keep the rows Excel has chosen.
                return (row, _) => sheet.Data.FindRow(row)?.Hidden != true;
        }
    }

    private static Func<int, int, bool> CreateTest(Worksheet sheet, S.CustomFilter filter)
    {
        var text = filter.Val?.Value ?? string.Empty;
        var kind = filter.Operator?.Value ?? S.FilterOperatorValues.Equal;
        if (kind == S.FilterOperatorValues.Equal || kind == S.FilterOperatorValues.NotEqual)
        {
            var isExpected = kind == S.FilterOperatorValues.Equal;
            if (text is " " or "")
            {
                return (row, column) => ValueOf(sheet, row, column) is null == isExpected;
            }

            var pattern = new FindCriteria(
                text, XlFindLookIn.xlValues, XlLookAt.xlWhole, XlSearchOrder.xlByRows, XlSearchDirection.xlNext, MatchCase: false).ToRegex();
            var expected = ToNumber(text);
            return (row, column) => isExpected == (ValueOf(sheet, row, column) is double number && expected is not null
                ? number == expected
                : pattern.IsMatch(TextOf(sheet, row, column)));
        }

        Func<int, bool> accepts = kind == S.FilterOperatorValues.GreaterThan ? result => result > 0
            : kind == S.FilterOperatorValues.GreaterThanOrEqual ? result => result >= 0
            : kind == S.FilterOperatorValues.LessThan ? result => result < 0
            : result => result <= 0;
        return ToNumber(text) is { } bound
            ? (row, column) => ValueOf(sheet, row, column) is double number && accepts(number.CompareTo(bound))
            : (row, column) => ValueOf(sheet, row, column) is string value && accepts(StringComparer.CurrentCultureIgnoreCase.Compare(value, text));
    }

    private static double? ToNumber(string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : null;

    private static object? ValueOf(Worksheet sheet, int row, int column) => sheet.Cells[row, column].Value2;

    private static string TextOf(Worksheet sheet, int row, int column) => sheet.Cells[row, column].Text;
}
