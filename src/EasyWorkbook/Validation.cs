using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Data validation of a range. Properties describe the rule of its first cell.</summary>
public sealed class Validation
{
    private const int MaxListLength = 255;

    private static readonly EnumMap<XlDVType, S.DataValidationValues> Types = new(
        (XlDVType.xlValidateInputOnly, S.DataValidationValues.None),
        (XlDVType.xlValidateWholeNumber, S.DataValidationValues.Whole),
        (XlDVType.xlValidateDecimal, S.DataValidationValues.Decimal),
        (XlDVType.xlValidateList, S.DataValidationValues.List),
        (XlDVType.xlValidateDate, S.DataValidationValues.Date),
        (XlDVType.xlValidateTime, S.DataValidationValues.Time),
        (XlDVType.xlValidateTextLength, S.DataValidationValues.TextLength),
        (XlDVType.xlValidateCustom, S.DataValidationValues.Custom));

    private static readonly EnumMap<XlDVAlertStyle, S.DataValidationErrorStyleValues> AlertStyles = new(
        (XlDVAlertStyle.xlValidAlertStop, S.DataValidationErrorStyleValues.Stop),
        (XlDVAlertStyle.xlValidAlertWarning, S.DataValidationErrorStyleValues.Warning),
        (XlDVAlertStyle.xlValidAlertInformation, S.DataValidationErrorStyleValues.Information));

    private static readonly EnumMap<XlFormatConditionOperator, S.DataValidationOperatorValues> Operators = new(
        (XlFormatConditionOperator.xlBetween, S.DataValidationOperatorValues.Between),
        (XlFormatConditionOperator.xlNotBetween, S.DataValidationOperatorValues.NotBetween),
        (XlFormatConditionOperator.xlEqual, S.DataValidationOperatorValues.Equal),
        (XlFormatConditionOperator.xlNotEqual, S.DataValidationOperatorValues.NotEqual),
        (XlFormatConditionOperator.xlGreater, S.DataValidationOperatorValues.GreaterThan),
        (XlFormatConditionOperator.xlLess, S.DataValidationOperatorValues.LessThan),
        (XlFormatConditionOperator.xlGreaterEqual, S.DataValidationOperatorValues.GreaterThanOrEqual),
        (XlFormatConditionOperator.xlLessEqual, S.DataValidationOperatorValues.LessThanOrEqual));

    private readonly Range _range;

    internal Validation(Range range) => _range = range;

    /// <summary>Kind of the rule, or null when the cell has none.</summary>
    public XlDVType? Type => Find() is { } rule ? Types.Read(rule.Type?.Value) : null;

    /// <summary>Comparison used by numbers, dates and lengths.</summary>
    public XlFormatConditionOperator Operator => Operators.Read(Find()?.Operator?.Value);

    /// <summary>What happens when invalid data is entered.</summary>
    public XlDVAlertStyle AlertStyle => AlertStyles.Read(Find()?.ErrorStyle?.Value);

    /// <summary>First value or formula. For lists given as text, the text itself.</summary>
    public string Formula1 => Read(rule => rule.Formula1?.Text);

    /// <summary>Second value or formula.</summary>
    public string Formula2 => Read(rule => rule.Formula2?.Text);

    /// <summary>Accepts empty cells.</summary>
    public bool IgnoreBlank
    {
        get => Find()?.AllowBlank?.Value ?? false;
        set => Change(rule => rule.AllowBlank = value);
    }

    /// <summary>Shows an arrow with the list of values.</summary>
    public bool InCellDropdown
    {
        // The file attribute has the opposite meaning, despite its name.
        get => !(Find()?.ShowDropDown?.Value ?? false);
        set => Change(rule => rule.ShowDropDown = value ? null : true);
    }

    /// <summary>Shows the input message when the cell is selected.</summary>
    public bool ShowInput
    {
        get => Find()?.ShowInputMessage?.Value ?? false;
        set => Change(rule => rule.ShowInputMessage = value);
    }

    /// <summary>Shows a message when invalid data is entered.</summary>
    public bool ShowError
    {
        get => Find()?.ShowErrorMessage?.Value ?? false;
        set => Change(rule => rule.ShowErrorMessage = value);
    }

    /// <summary>Title of the input message, up to 32 characters.</summary>
    public string InputTitle
    {
        get => Find()?.PromptTitle?.Value ?? string.Empty;
        set => Change(rule => rule.PromptTitle = Limited(value, 32));
    }

    /// <summary>Text of the input message, up to 255 characters.</summary>
    public string InputMessage
    {
        get => Find()?.Prompt?.Value ?? string.Empty;
        set => Change(rule => rule.Prompt = Limited(value, 255));
    }

    /// <summary>Title of the error message, up to 32 characters.</summary>
    public string ErrorTitle
    {
        get => Find()?.ErrorTitle?.Value ?? string.Empty;
        set => Change(rule => rule.ErrorTitle = Limited(value, 32));
    }

    /// <summary>Text of the error message, up to 255 characters.</summary>
    public string ErrorMessage
    {
        get => Find()?.Error?.Value ?? string.Empty;
        set => Change(rule => rule.Error = Limited(value, 255));
    }

    /// <summary>Adds a rule. As in VBA, delete the existing one first.</summary>
    /// <param name="Type">Kind of the rule.</param>
    /// <param name="AlertStyle">What happens when invalid data is entered.</param>
    /// <param name="Operator">Comparison.</param>
    /// <param name="Formula1">Value, formula that starts with <c>=</c>, or for lists also text such as <c>"Yes,No"</c>.
    /// References are relative to the first cell of the range.</param>
    /// <param name="Formula2">Second value for xlBetween and xlNotBetween.</param>
    public void Add(
        XlDVType Type,
        XlDVAlertStyle AlertStyle = XlDVAlertStyle.xlValidAlertStop,
        XlFormatConditionOperator Operator = XlFormatConditionOperator.xlBetween,
        object? Formula1 = null,
        object? Formula2 = null)
    {
        var frame = _range.Worksheet.Frame;
        if (frame.Descendants<S.DataValidation>().Any(rule => AreaList.Overlap(RuleStore.AreasOf(rule), _range.CellAreas)))
        {
            throw new InvalidOperationException("The range already has data validation. Call Validation.Delete first.");
        }

        if (Formula1 is null && Type != XlDVType.xlValidateInputOnly)
        {
            throw new ArgumentException("Formula1 is required.", nameof(Formula1));
        }

        var usesOperator = Type is not (XlDVType.xlValidateInputOnly or XlDVType.xlValidateList or XlDVType.xlValidateCustom);
        var isBetween = usesOperator && Operator is XlFormatConditionOperator.xlBetween or XlFormatConditionOperator.xlNotBetween;
        if (isBetween && Formula2 is null)
        {
            throw new ArgumentException($"Formula2 is required for {Operator}.", nameof(Formula2));
        }

        var element = new S.DataValidation
        {
            Type = Types[Type],
            ErrorStyle = AlertStyle == XlDVAlertStyle.xlValidAlertStop ? null : AlertStyles[AlertStyle],
            Operator = usesOperator && Operator != XlFormatConditionOperator.xlBetween ? Operators[Operator] : null,
            AllowBlank = true,
            ShowInputMessage = true,
            ShowErrorMessage = true,
            Formula1 = Formula1 is null ? null : new S.Formula1(ToFormula(Type, Formula1)),
            Formula2 = isBetween ? new S.Formula2(ToFormula(Type, Formula2!)) : null,
        };
        RuleStore.SetAreas(element, [.. _range.CellAreas]);
        Append(element);
    }

    /// <summary>Removes validation from the range.</summary>
    public void Delete()
    {
        RuleStore.ClearValidations(_range.Worksheet.Frame, _range.CellAreas);
        _range.Worksheet.Workbook.Saved = false;
    }

    private static string Limited(string? text, int length) => text is null || text.Length <= length
        ? text ?? string.Empty
        : throw new ArgumentException($"The text can have at most {length} characters.");

    private string ToFormula(XlDVType type, object value)
    {
        if (type == XlDVType.xlValidateList && value is string text && !text.StartsWith('='))
        {
            return text.Length <= MaxListLength
                ? RuleStore.Quote(text)
                : throw new ArgumentException($"A list can have at most {MaxListLength} characters. Put longer lists in cells.");
        }

        return RuleStore.ToFormula(_range.Worksheet.Workbook, value);
    }

    private string Read(Func<S.DataValidation, string?> read)
    {
        if (Find() is not { } rule || read(rule) is not { } text)
        {
            return string.Empty;
        }

        return rule.Type?.Value == S.DataValidationValues.List && text is ['"', .., '"'] ? text[1..^1].Replace("\"\"", "\"") : RuleStore.FromFormula(text);
    }

    private S.DataValidation? Find() => _range.Worksheet.Frame.Descendants<S.DataValidation>()
        .FirstOrDefault(rule => RuleStore.AreasOf(rule).Exists(area => area.Contains(_range.Row, _range.Column)));

    /// <summary>Changes the rule. When it covers more cells than the range, the range gets its own copy.</summary>
    private void Change(Action<S.DataValidation> change)
    {
        var rule = Find() ?? throw new InvalidOperationException("The range has no data validation. Call Validation.Add first.");
        if (AreaList.Subtract(RuleStore.AreasOf(rule), _range.CellAreas).Count > 0)
        {
            var copy = (S.DataValidation)rule.CloneNode(true);
            RuleStore.ClearValidations(_range.Worksheet.Frame, _range.CellAreas);
            RuleStore.SetAreas(copy, [.. _range.CellAreas]);
            Append(copy);
            rule = copy;
        }

        change(rule);
        _range.Worksheet.Workbook.Saved = false;
    }

    private void Append(S.DataValidation element)
    {
        RuleStore.Append(_range.Worksheet.Frame, element);
        _range.Worksheet.Workbook.Saved = false;
    }
}
