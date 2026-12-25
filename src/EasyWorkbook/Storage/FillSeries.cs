using System.Globalization;
using System.Text.RegularExpressions;

namespace EasyWorkbook.Storage;

/// <summary>Finds out how cells continue when they are filled: numbers, dates, names of days and months, numbered texts.</summary>
internal static partial class FillSeries
{
    private const string Number = "number";
    private const string Date = "date";

    /// <summary>Names of days and months in the current culture and in English.</summary>
    /// <remarks>Lists of months end with an empty name, meant for calendars with 13 months.</remarks>
    private static IEnumerable<(string Key, string[] Names)> Lists => new[] { CultureInfo.CurrentCulture, CultureInfo.InvariantCulture }
        .SelectMany(culture => new[]
        {
            culture.DateTimeFormat.DayNames, culture.DateTimeFormat.AbbreviatedDayNames,
            culture.DateTimeFormat.MonthNames, culture.DateTimeFormat.AbbreviatedMonthNames,
        })
        .Select((names, index) => ($"list {index}", names.Where(name => name.Length > 0).ToArray()));

    /// <summary>
    /// Returns a function from the position, counted from 0 at the first source cell, to its value. The function
    /// returns null where the source cell should only be copied.
    /// </summary>
    public static Func<int, object?> Create(Workbook workbook, IReadOnlyList<Cell?> source, XlAutoFillType type)
    {
        if (type is XlAutoFillType.xlFillCopy or XlAutoFillType.xlFillFormats or XlAutoFillType.xlFillValues)
        {
            return _ => null;
        }

        // Neighbours of the same kind make one series; the whole pattern of series is repeated.
        var lists = Lists.ToList();
        var items = new (Func<double, object?> ValueAt, int Start, int Length)[source.Count];
        var start = 0;
        while (start < source.Count)
        {
            var kinds = KindsOf(source[start]);
            var end = start + 1;
            while (kinds.Count > 0 && end < source.Count && kinds.Intersect(KindsOf(source[end])).ToList() is { Count: > 0 } common)
            {
                kinds = common;
                end++;
            }

            var cells = source.Skip(start).Take(end - start).Select(cell => cell?.PlainValue).ToList();
            var valueAt = kinds.Count == 0 ? _ => null : Continue(kinds[0], cells);
            Array.Fill(items, (valueAt, start, end - start), start, end - start);
            start = end;
        }

        return position =>
        {
            var index = ((position % source.Count) + source.Count) % source.Count;
            var cycle = (position - index) / source.Count;
            var (valueAt, first, length) = items[index];
            return valueAt(index - first + ((double)cycle * length));
        };

        List<string> KindsOf(Cell? cell) => cell switch
        {
            null or { Formula: not null } or { IsSpillResult: true } => [],
            { Value: double } => [workbook.StyleRegistry.IsDate(cell.Style) ? Date : Number],
            { PlainValue: string text } => lists.Where(list => list.Names.Contains(text, StringComparer.CurrentCultureIgnoreCase)).Select(list => list.Key)
                .Concat(NumberedText().Match(text) is { Success: true } match ? [NumberedKey(match)] : []).ToList(),
            _ => [],
        };

        Func<double, object?> Continue(string kind, List<object?> values) => kind switch
        {
            Number => ContinueNumbers(values.ConvertAll(value => (double)value!), type),
            Date => ContinueDates(workbook, values.ConvertAll(value => (double)value!), type),
            _ when lists.Find(list => list.Key == kind).Names is { } names => ContinueNames(values.ConvertAll(value => (string)value!), names),
            _ => ContinueTexts(values.ConvertAll(value => NumberedText().Match((string)value!))),
        };
    }

    private static Func<double, object?> ContinueNumbers(List<double> values, XlAutoFillType type)
    {
        if (type == XlAutoFillType.xlGrowthTrend)
        {
            if (values.Exists(value => value <= 0))
            {
                throw new ArgumentException("xlGrowthTrend works with positive numbers only.");
            }

            var line = Line(values.ConvertAll(Math.Log), step: 0);
            return position => Rounded(Math.Exp(line(position)));
        }

        if (values.Count == 1 && type != XlAutoFillType.xlFillSeries)
        {
            return _ => null;
        }

        var trend = Line(values, step: 1);
        return position => Rounded(trend(position));
    }

    private static Func<double, object?> ContinueDates(Workbook workbook, List<double> values, XlAutoFillType type)
    {
        if (workbook.ToDate(values[0]) is not { } first)
        {
            return _ => null;
        }

        var months = values.ConvertAll(value => workbook.ToDate(value) is { } date ? MonthsBetween(first, date) : null);
        var step = values.Count == 1 ? null : months[1];
        var areMonthEnds = values.Count > 1 && values.TrueForAll(value => workbook.ToDate(value) is { } date && IsMonthEnd(date));
        switch (type)
        {
            case XlAutoFillType.xlFillWeekdays:
                var weekdays = values.Count > 1 && workbook.ToDate(values[1]) is { } second ? WeekdayNumber(second) - WeekdayNumber(first) : 1;
                return position => workbook.ToSerial(AddWeekdays(first, (int)position * (weekdays == 0 ? 1 : weekdays)));
            case XlAutoFillType.xlFillMonths:
                return position => InMonths(position * (step ?? 1));
            case XlAutoFillType.xlFillYears:
                return position => InMonths(position * (step is { } value && value % 12 == 0 ? value : 12));
        }

        // Dates on the same day of different months continue by months, others by days, and times by hours.
        if (type != XlAutoFillType.xlFillDays && step is { } monthly and not 0 && !months.Where((value, index) => value != index * monthly).Any())
        {
            return position => InMonths(position * monthly);
        }

        var isTime = values.TrueForAll(value => value is > 0 and < 1);
        var trend = Line(values, step: isTime ? 1 / 24.0 : 1);
        return position => Rounded(trend(position));

        object InMonths(double count)
        {
            var date = first.AddMonths((int)count);
            return workbook.ToSerial(areMonthEnds ? date.AddDays(DateTime.DaysInMonth(date.Year, date.Month) - date.Day) : date);
        }
    }

    private static Func<double, object?> ContinueNames(List<string> values, string[] names)
    {
        var numbers = new List<double>();
        foreach (var value in values)
        {
            // After December comes the January of the next year, so that the line keeps its direction.
            var number = Array.FindIndex(names, name => name.Equals(value, StringComparison.CurrentCultureIgnoreCase));
            numbers.Add(numbers.Count > 0 && number < numbers[^1] ? number + (Math.Ceiling((numbers[^1] - number) / names.Length) * names.Length) : number);
        }

        var line = Line(numbers, step: 1);
        return position => WithCaseOf(values[0], names[Modulo(Math.Round(line(position)), names.Length)]);
    }

    private static Func<double, object?> ContinueTexts(List<Match> values)
    {
        var (prefix, digits, suffix) = (values[0].Groups["prefix"].Value, values[0].Groups["digits"].Value, values[0].Groups["suffix"].Value);
        var numbers = values.ConvertAll(match => double.Parse(match.Groups["digits"].Value, CultureInfo.InvariantCulture));
        var line = Line(numbers, step: 1);
        var isQuarter = suffix.Length == 0 && Quarter().IsMatch(prefix) && numbers.TrueForAll(number => number is >= 1 and <= 4);
        var format = digits[0] == '0' ? new string('0', digits.Length) : "0";
        return position =>
        {
            var number = Math.Round(line(position));
            number = isQuarter ? Modulo(number - 1, 4) + 1 : Math.Abs(number);
            return prefix + number.ToString(format, CultureInfo.InvariantCulture) + suffix;
        };
    }

    /// <summary>The straight line nearest to the values; for a single one, the line with the given step.</summary>
    private static Func<double, double> Line(List<double> values, double step)
    {
        if (values.Count > 1)
        {
            var middle = (values.Count - 1) / 2.0;
            var average = values.Average();
            step = values.Select((value, index) => (index - middle) * (value - average)).Sum()
                / values.Select((_, index) => (index - middle) * (index - middle)).Sum();
            return position => average + (step * (position - middle));
        }

        return position => values[0] + (step * position);
    }

    /// <summary>Whole months between dates on the same day of the month, or on the last days of months; null for other dates.</summary>
    private static int? MonthsBetween(DateTime first, DateTime second)
    {
        var months = ((second.Year - first.Year) * 12) + second.Month - first.Month;
        return first.AddMonths(months) == second || (first.TimeOfDay == second.TimeOfDay && IsMonthEnd(first) && IsMonthEnd(second)) ? months : null;
    }

    private static bool IsMonthEnd(DateTime date) => date.Day == DateTime.DaysInMonth(date.Year, date.Month);

    /// <summary>Number of weekdays before the date, counted from a Monday. A weekend counts as the Friday before it.</summary>
    private static int WeekdayNumber(DateTime date)
    {
        var (weeks, day) = Math.DivRem((date.Date - DateTime.MinValue).Days, 7);
        return (weeks * 5) + Math.Min(day, 4);
    }

    private static DateTime AddWeekdays(DateTime date, int count)
    {
        if (count == 0)
        {
            return date;
        }

        // Going back, a weekend counts as the Monday after it.
        var isWeekend = date.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday;
        var number = WeekdayNumber(date) + count + (isWeekend && count < 0 ? 1 : 0);
        return DateTime.MinValue.AddDays((number / 5 * 7) + (number % 5)) + date.TimeOfDay;
    }

    private static int Modulo(double value, int divisor) => (int)(value - (Math.Floor(value / divisor) * divisor));

    /// <summary>Excel keeps 15 digits, which also hides errors of binary fractions.</summary>
    private static double Rounded(double value) => double.Parse(value.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);

    private static string WithCaseOf(string pattern, string name) =>
        pattern.Length > 1 && pattern == pattern.ToUpper(CultureInfo.CurrentCulture) ? name.ToUpper(CultureInfo.CurrentCulture)
        : pattern == pattern.ToLower(CultureInfo.CurrentCulture) ? name.ToLower(CultureInfo.CurrentCulture)
        : char.ToUpper(name[0], CultureInfo.CurrentCulture) + name[1..];

    private static string NumberedKey(Match match) => $"text {match.Groups["prefix"].Value}|{match.Groups["suffix"].Value}";

    /// <summary>A number at the end of a text or, followed by a space, at its beginning. Numbers above 15 digits are not exact.</summary>
    [GeneratedRegex(@"^(?:(?<prefix>|.*[^0-9])(?<digits>[0-9]{1,15})(?<suffix>)|(?<prefix>)(?<digits>[0-9]{1,15})(?<suffix> .*))$", RegexOptions.Singleline)]
    private static partial Regex NumberedText();

    [GeneratedRegex(@"^(?:Q|Qtr|Quarter) ?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex Quarter();
}
