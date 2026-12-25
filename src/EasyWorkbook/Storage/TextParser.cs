using System.Globalization;
using System.Text.RegularExpressions;

namespace EasyWorkbook.Storage;

/// <summary>Recognizes numbers, dates and logical values in text.</summary>
internal sealed partial class TextParser
{
    private readonly CultureInfo _culture = CultureInfo.CurrentCulture;
    private readonly string _decimal;
    private readonly Regex _number;

    public TextParser(string? decimalSeparator, string? thousandsSeparator)
    {
        _decimal = decimalSeparator is { Length: > 0 } ? decimalSeparator : _culture.NumberFormat.NumberDecimalSeparator;
        if (thousandsSeparator == _decimal)
        {
            throw new ArgumentException("DecimalSeparator and ThousandsSeparator must be different.");
        }

        var thousands = thousandsSeparator is { Length: > 0 } ? thousandsSeparator : _culture.NumberFormat.NumberGroupSeparator;

        // Cultures that group digits with a hard space are typed with a usual one.
        var group = string.IsNullOrWhiteSpace(thousands) || thousands == _decimal ? @"\s" : Regex.Escape(thousands);
        _number = new Regex(
            $@"^\s*(?<sign>[+-]?)(?<whole>[0-9]{{1,3}}(?:{group}[0-9]{{3}})+|[0-9]*)(?:{Regex.Escape(_decimal)}(?<fraction>[0-9]*))?(?<exponent>[eE][+-]?[0-9]+)?(?<minus>-?)(?<percent>%?)\s*$",
            RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);
    }

    public object? Parse(string text, XlColumnDataType type)
    {
        if (text.Length == 0)
        {
            return null;
        }

        return type switch
        {
            XlColumnDataType.xlTextFormat => text,
            XlColumnDataType.xlGeneralFormat => ParseNumber(text) ?? ParseLogical(text) ?? ParseDate(text) ?? text,
            _ => ParseDate(text, OrderOf(type)) ?? text,
        };
    }

    private static string OrderOf(XlColumnDataType type) => type switch
    {
        XlColumnDataType.xlMDYFormat => "MDY",
        XlColumnDataType.xlDMYFormat => "DMY",
        XlColumnDataType.xlYMDFormat => "YMD",
        XlColumnDataType.xlMYDFormat => "MYD",
        XlColumnDataType.xlDYMFormat => "DYM",
        XlColumnDataType.xlYDMFormat => "YDM",
        _ => throw new ArgumentOutOfRangeException(nameof(type)),
    };

    private static object? ParseLogical(string text) => bool.TryParse(text, out var value) ? value : null;

    private object? ParseNumber(string text)
    {
        var match = _number.Match(text);
        var whole = string.Concat(match.Groups["whole"].Value.Where(char.IsAsciiDigit));
        var fraction = match.Groups["fraction"].Value;
        if (!match.Success || (whole.Length == 0 && fraction.Length == 0) || (match.Groups["sign"].Length > 0 && match.Groups["minus"].Length > 0))
        {
            return null;
        }

        var plain = $"{match.Groups["sign"].Value}0{whole}.{fraction}0{match.Groups["exponent"].Value}";
        var number = double.Parse(plain, CultureInfo.InvariantCulture);
        number = match.Groups["minus"].Length > 0 ? -number : number;
        number = match.Groups["percent"].Length > 0 ? number / 100 : number;
        return double.IsFinite(number) ? number : null;
    }

    /// <summary>Dates in the short format of the current culture, with an optional time, and ISO dates.</summary>
    private object? ParseDate(string text)
    {
        var format = _culture.DateTimeFormat;
        string[] formats =
        [
            format.ShortDatePattern,
            $"{format.ShortDatePattern} {format.ShortTimePattern}",
            $"{format.ShortDatePattern} {format.LongTimePattern}",
            "yyyy-MM-dd",
            "yyyy-MM-dd HH:mm",
            "yyyy-MM-dd HH:mm:ss",
        ];
        return IsDate(text, formats, _culture, out var date) ? date : null;
    }

    private object? ParseDate(string text, string order)
    {
        // Short codes accept one or two digits; without separators each part has a fixed length.
        var parts = Separators().Split(text.Trim());
        string[] formats = parts.Length == 3
            ? [Pattern("/", "d", "M", "yyyy"), Pattern("/", "d", "M", "yy"), Pattern("/", "d", "MMM", "yyyy"), Pattern("/", "d", "MMMM", "yyyy")]
            : [Pattern(string.Empty, "dd", "MM", "yyyy"), Pattern(string.Empty, "dd", "MM", "yy")];
        var joined = string.Join('/', parts);
        return IsDate(joined, formats, _culture, out var date) || IsDate(joined, formats, CultureInfo.InvariantCulture, out date) ? date : null;

        string Pattern(string separator, string day, string month, string year) => string.Join(
            separator.Length == 0 ? separator : "'/'", order.Select(part => part switch { 'D' => day, 'M' => month, _ => year }));
    }

    private static bool IsDate(string text, string[] formats, CultureInfo culture, out DateTime date) =>
        DateTime.TryParseExact(text, formats, culture, DateTimeStyles.AllowWhiteSpaces, out date) && date.Year >= 1900;

    [GeneratedRegex(@"[-/.\s]+")]
    private static partial Regex Separators();
}
