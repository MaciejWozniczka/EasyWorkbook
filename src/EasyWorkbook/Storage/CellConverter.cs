using System.Globalization;

namespace EasyWorkbook.Storage;

/// <summary>Converts cell values to types of .NET.</summary>
internal static class CellConverter
{
    /// <summary>True for types that fit in one cell, as opposed to objects with properties.</summary>
    public static bool IsSimple(Type type)
    {
        var target = Nullable.GetUnderlyingType(type) ?? type;
        return target.IsPrimitive || target.IsEnum || target == typeof(string) || target == typeof(decimal) || target == typeof(object)
            || target == typeof(DateTime) || target == typeof(DateOnly) || target == typeof(TimeOnly) || target == typeof(TimeSpan)
            || target == typeof(DateTimeOffset) || target == typeof(Guid) || target == typeof(XlCVError);
    }

    /// <summary>Converts the value of a cell. Numbers and dates written as text are read in the current culture.</summary>
    /// <param name="value">Contents of the cell, with dates as <see cref="DateTime"/>.</param>
    /// <param name="type">Type to return; null values are allowed only for types that accept them.</param>
    /// <param name="workbook">Workbook of the cell, which decides how dates are counted.</param>
    /// <exception cref="FormatException">The value does not fit the type.</exception>
    public static object? Convert(object? value, Type type, Workbook workbook)
    {
        var target = Nullable.GetUnderlyingType(type) ?? type;
        if (value is null || (value is string { Length: 0 } && target != typeof(string) && target != typeof(object)))
        {
            // As in VBA, an empty cell is 0 for types without null.
            return type.IsValueType && target == type ? Activator.CreateInstance(type) : null;
        }

        if (target.IsInstanceOfType(value))
        {
            return value;
        }

        try
        {
            return ConvertTo(target, value, workbook);
        }
        catch (Exception exception) when (exception is FormatException or InvalidCastException or OverflowException or ArgumentException)
        {
            throw new FormatException($"'{value}' is not a value of type {target.Name}.", exception);
        }
    }

    private static object ConvertTo(Type target, object value, Workbook workbook)
    {
        var culture = CultureInfo.CurrentCulture;
        if (value is XlCVError error && target != typeof(string))
        {
            throw new InvalidCastException(ErrorText.Format(error));
        }

        if (target == typeof(string))
        {
            return value is XlCVError code ? ErrorText.Format(code) : System.Convert.ToString(value, culture)!;
        }

        if (target.IsEnum)
        {
            return value is string name ? Enum.Parse(target, name, ignoreCase: true) : Enum.ToObject(target, System.Convert.ToInt64(value, culture));
        }

        if (target == typeof(Guid))
        {
            return Guid.Parse((string)value);
        }

        if (target == typeof(DateTime))
        {
            return ToDate(value, workbook);
        }

        if (target == typeof(DateTimeOffset))
        {
            return new DateTimeOffset(ToDate(value, workbook));
        }

        if (target == typeof(DateOnly))
        {
            return DateOnly.FromDateTime(ToDate(value, workbook));
        }

        if (target == typeof(TimeSpan) || target == typeof(TimeOnly))
        {
            var time = value switch
            {
                string text => TimeSpan.Parse(text, culture),
                DateTime date => TimeSpan.FromDays(workbook.ToSerial(date)),
                _ => TimeSpan.FromDays((double)value),
            };
            return target == typeof(TimeSpan) ? time : TimeOnly.FromTimeSpan(time);
        }

        return System.Convert.ChangeType(value is DateTime moment ? workbook.ToSerial(moment) : value, target, culture);
    }

    private static DateTime ToDate(object value, Workbook workbook) => value switch
    {
        DateTime date => date,
        string text => DateTime.Parse(text, CultureInfo.CurrentCulture),
        double number => workbook.ToDate(number) ?? throw new OverflowException(),
        _ => throw new InvalidCastException(),
    };
}
