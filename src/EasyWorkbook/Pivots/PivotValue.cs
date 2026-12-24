using System.Globalization;
using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Pivots;

/// <summary>A distinct value of a pivot field. <see cref="Value"/> has the same types as a cell; dates also have <see cref="Date"/>.</summary>
internal sealed record PivotValue(object? Value, DateTime? Date = null)
{
    private const string DateFormat = "s";

    /// <summary>Order of new items: like sorting, with empty cells last.</summary>
    public static IComparer<PivotValue> Order { get; } = Comparer<PivotValue>.Create(
        (left, right) => RowSorter.CompareValues(left.Value, right.Value, descending: false, StringComparer.CurrentCultureIgnoreCase));

    /// <summary>Pivot tables do not tell apart texts that differ only in case.</summary>
    public static IEqualityComparer<PivotValue> Comparer { get; } = EqualityComparer<PivotValue>.Create(
        (left, right) => Equals(left!.Key, right!.Key), value => value.Key.GetHashCode());

    /// <summary>Name of the item as shown in Excel.</summary>
    public string Name => this switch
    {
        { Date: { } date } => date.ToString(date.TimeOfDay == TimeSpan.Zero ? "d" : "G", CultureInfo.CurrentCulture),
        { Value: null } => "(blank)",
        { Value: bool value } => value ? "TRUE" : "FALSE",
        { Value: XlCVError error } => ErrorText.Format(error),
        _ => Convert.ToString(Value, CultureInfo.CurrentCulture)!,
    };

    private object Key => Value switch
    {
        null => DBNull.Value,
        string text => text.ToUpperInvariant(),
        _ => Date ?? Value,
    };

    public static PivotValue Read(Workbook workbook, OpenXmlElement element) => element switch
    {
        S.StringItem { Val.Value: { } text } => new PivotValue(text),
        S.NumberItem { Val.Value: var number } => new PivotValue(number),
        S.DateTimeItem { Val: { } date } => new PivotValue(workbook.ToSerial(date.Value), date.Value),
        S.BooleanItem { Val.Value: var value } => new PivotValue(value),
        S.ErrorItem { Val.Value: { } text } => new PivotValue(ErrorText.Parse(text)),
        _ => new PivotValue(Value: null),
    };

    /// <summary>Lists distinct values in a cache field and describes them as Excel requires.</summary>
    /// <param name="shared">Element to fill.</param>
    /// <param name="values">Distinct values.</param>
    /// <param name="isListed">False to write only the description, which is enough for fields used as values.</param>
    public static void Write(S.SharedItems shared, IReadOnlyList<PivotValue> values, bool isListed)
    {
        var numbers = values.Where(value => value is { Value: double, Date: null }).Select(value => (double)value.Value!).ToList();
        var dates = values.Where(value => value.Date is not null).Select(value => value.Date!.Value).ToList();
        var hasBlank = values.Any(value => value.Value is null);
        var hasText = values.Any(value => value.Value is not (null or double));
        var kinds = new[] { numbers.Count > 0, dates.Count > 0, hasText }.Count(isUsed => isUsed);

        shared.ClearAllAttributes();
        shared.RemoveAllChildren();
        shared.ContainsSemiMixedTypes = hasText || hasBlank || values.Count == 0 ? null : false;
        shared.ContainsNonDate = numbers.Count == 0 && !hasText && values.Count > 0 ? false : null;
        shared.ContainsDate = dates.Count > 0 ? true : null;
        shared.ContainsString = hasText || values.Count == 0 ? null : false;
        shared.ContainsBlank = hasBlank ? true : null;
        shared.ContainsMixedTypes = kinds > 1 ? true : null;
        if (numbers.Count > 0)
        {
            shared.ContainsNumber = true;
            shared.ContainsInteger = numbers.TrueForAll(double.IsInteger) ? true : null;
            shared.MinValue = numbers.Min();
            shared.MaxValue = numbers.Max();
        }

        if (dates.Count > 0)
        {
            shared.MinDate = ToAttribute(dates.Min());
            shared.MaxDate = ToAttribute(dates.Max().Date.AddDays(1));
        }

        if (isListed)
        {
            shared.LongText = values.Any(value => value.Value is string { Length: > 255 }) ? true : null;
            shared.Count = (uint)values.Count;
            shared.Append(values.Select(value => value.ToElement()));
        }
    }

    private static DateTimeValue ToAttribute(DateTime date) => new() { InnerText = date.ToString(DateFormat, CultureInfo.InvariantCulture) };

    private OpenXmlElement ToElement() => this switch
    {
        { Date: { } date } => new S.DateTimeItem { Val = ToAttribute(date) },
        { Value: double number } => new S.NumberItem { Val = number },
        { Value: string text } => new S.StringItem { Val = text },
        { Value: bool value } => new S.BooleanItem { Val = value },
        { Value: XlCVError error } => new S.ErrorItem { Val = ErrorText.Format(error) },
        _ => new S.MissingItem(),
    };
}
