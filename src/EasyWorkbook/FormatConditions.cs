using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Conditional formats that touch a range.</summary>
public sealed class FormatConditions : VbaCollection<ConditionalFormat>
{
    private readonly Range _range;

    internal FormatConditions(Range range) => _range = range;

    private protected override IReadOnlyList<ConditionalFormat> Items => _range.Worksheet.Frame.Elements<S.ConditionalFormatting>()
        .Where(item => AreaList.Overlap(RuleStore.AreasOf(item), _range.CellAreas))
        .SelectMany(item => item.Elements<S.ConditionalFormattingRule>())
        .OrderBy(rule => rule.Priority?.Value ?? 0)
        .Select(Wrap)
        .ToList();

    private string FirstCell => A1.CellName(_range.Row, _range.Column);

    /// <summary>Adds a condition; set its look with Font, Interior and Borders.</summary>
    /// <param name="Type">Kind of the condition. Color scales, data bars, icon sets, highest values, averages and unique values
    /// have their own methods.</param>
    /// <param name="Operator">Comparison for xlCellValue.</param>
    /// <param name="Formula1">Value, or formula that starts with <c>=</c>. References are relative to the first cell of the
    /// range.</param>
    /// <param name="Formula2">Second value for xlBetween and xlNotBetween.</param>
    /// <param name="String">Text for xlTextString.</param>
    /// <param name="TextOperator">Comparison for xlTextString.</param>
    public FormatCondition Add(
        XlFormatConditionType Type,
        XlFormatConditionOperator Operator = XlFormatConditionOperator.xlBetween,
        object? Formula1 = null,
        object? Formula2 = null,
        string? String = null,
        XlContainsOperator TextOperator = XlContainsOperator.xlContains)
    {
        var workbook = _range.Worksheet.Workbook;
        var rule = new S.ConditionalFormattingRule { Type = ConditionalFormat.Types[Type] };
        switch (Type)
        {
            case XlFormatConditionType.xlCellValue:
                rule.Operator = FormatCondition.Operators[Operator];
                rule.Append(new S.Formula(RuleStore.ToFormula(workbook, Formula1 ?? throw Missing(nameof(Formula1)))));
                if (Operator is XlFormatConditionOperator.xlBetween or XlFormatConditionOperator.xlNotBetween)
                {
                    rule.Append(new S.Formula(RuleStore.ToFormula(workbook, Formula2 ?? throw Missing(nameof(Formula2)))));
                }

                break;
            case XlFormatConditionType.xlExpression:
                var formula = Formula1 as string ?? throw Missing(nameof(Formula1));
                rule.Append(new S.Formula(RuleStore.ToFormula(workbook, formula.StartsWith('=') ? formula : "=" + formula)));
                break;
            case XlFormatConditionType.xlTextString:
                SetText(rule, String ?? throw Missing(nameof(String)), TextOperator);
                break;
            case XlFormatConditionType.xlBlanksCondition:
                rule.Append(new S.Formula($"LEN(TRIM({FirstCell}))=0"));
                break;
            case XlFormatConditionType.xlNoBlanksCondition:
                rule.Append(new S.Formula($"LEN(TRIM({FirstCell}))>0"));
                break;
            case XlFormatConditionType.xlErrorsCondition:
                rule.Append(new S.Formula($"ISERROR({FirstCell})"));
                break;
            case XlFormatConditionType.xlNoErrorsCondition:
                rule.Append(new S.Formula($"NOT(ISERROR({FirstCell}))"));
                break;
            default:
                throw new ArgumentException($"Use the method for {Type}, for example AddColorScale or AddTop10.", nameof(Type));
        }

        return new FormatCondition(_range.Worksheet, Append(rule));
    }

    /// <summary>Adds a color scale with typical colors, which can be changed later.</summary>
    /// <param name="ColorScaleType">Number of colors: 2 or 3.</param>
    public ColorScale AddColorScale(int ColorScaleType)
    {
        var points = ColorScaleType switch
        {
            2 => new[] { (S.ConditionalFormatValueObjectValues.Min, "FFFFEF9C"), (S.ConditionalFormatValueObjectValues.Max, "FF63BE7B") },
            3 => [(S.ConditionalFormatValueObjectValues.Min, "FFF8696B"), (S.ConditionalFormatValueObjectValues.Percentile, "FFFFEB84"),
                (S.ConditionalFormatValueObjectValues.Max, "FF63BE7B")],
            _ => throw new ArgumentOutOfRangeException(nameof(ColorScaleType), "A color scale has 2 or 3 colors."),
        };
        var scale = new S.ColorScale(points.Select(point => new S.ConditionalFormatValueObject
        {
            Type = point.Item1, Val = (point.Item1 == S.ConditionalFormatValueObjectValues.Percentile ? "50" : null).ToAttribute(),
        }));
        scale.Append(points.Select(point => new S.Color { Rgb = point.Item2 }));
        return new ColorScale(_range.Worksheet, Append(new S.ConditionalFormattingRule(scale) { Type = S.ConditionalFormatValues.ColorScale }));
    }

    /// <summary>Adds data bars.</summary>
    public Databar AddDatabar()
    {
        var bar = new S.DataBar(
            new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Min },
            new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Max },
            new S.Color { Rgb = "FF638EC6" });
        return new Databar(_range.Worksheet, Append(new S.ConditionalFormattingRule(bar) { Type = S.ConditionalFormatValues.DataBar }));
    }

    /// <summary>Adds an icon set with three traffic lights.</summary>
    public IconSetCondition AddIconSetCondition()
    {
        var rule = Append(new S.ConditionalFormattingRule(new S.IconSet()) { Type = S.ConditionalFormatValues.IconSet });
        return new IconSetCondition(_range.Worksheet, rule) { IconSet = XlIconSet.xl3TrafficLights1 };
    }

    /// <summary>Adds a condition for the highest or lowest values; by default the 10 highest.</summary>
    public Top10 AddTop10() => new(_range.Worksheet, Append(new S.ConditionalFormattingRule { Type = S.ConditionalFormatValues.Top10, Rank = 10 }));

    /// <summary>Adds a condition for values above or below the average.</summary>
    public AboveAverage AddAboveAverage() =>
        new(_range.Worksheet, Append(new S.ConditionalFormattingRule { Type = S.ConditionalFormatValues.AboveAverage }));

    /// <summary>Adds a condition for unique or repeated values; by default repeated.</summary>
    public UniqueValues AddUniqueValues() =>
        new(_range.Worksheet, Append(new S.ConditionalFormattingRule { Type = S.ConditionalFormatValues.DuplicateValues }));

    /// <summary>Removes conditional formats from the range. Other cells keep theirs.</summary>
    public void Delete()
    {
        RuleStore.ClearFormats(_range.Worksheet.Frame, _range.CellAreas);
        _range.Worksheet.Workbook.Saved = false;
    }

    private static ArgumentException Missing(string parameter) => new($"{parameter} is required for this condition.", parameter);

    private void SetText(S.ConditionalFormattingRule rule, string text, XlContainsOperator comparison)
    {
        var quoted = RuleStore.Quote(text);
        var (type, kind, formula) = comparison switch
        {
            XlContainsOperator.xlContains => (S.ConditionalFormatValues.ContainsText, S.ConditionalFormattingOperatorValues.ContainsText,
                $"NOT(ISERROR(SEARCH({quoted},{FirstCell})))"),
            XlContainsOperator.xlDoesNotContain => (S.ConditionalFormatValues.NotContainsText, S.ConditionalFormattingOperatorValues.NotContains,
                $"ISERROR(SEARCH({quoted},{FirstCell}))"),
            XlContainsOperator.xlBeginsWith => (S.ConditionalFormatValues.BeginsWith, S.ConditionalFormattingOperatorValues.BeginsWith,
                $"LEFT({FirstCell},LEN({quoted}))={quoted}"),
            _ => (S.ConditionalFormatValues.EndsWith, S.ConditionalFormattingOperatorValues.EndsWith,
                $"RIGHT({FirstCell},LEN({quoted}))={quoted}"),
        };
        (rule.Type, rule.Operator, rule.Text) = (type, kind, text);
        rule.Append(new S.Formula(formula));
    }

    private ConditionalFormat Wrap(S.ConditionalFormattingRule rule)
    {
        var sheet = _range.Worksheet;
        return ConditionalFormat.Types.Read(rule.Type?.Value) switch
        {
            XlFormatConditionType.xlColorScale => new ColorScale(sheet, rule),
            XlFormatConditionType.xlDatabar => new Databar(sheet, rule),
            XlFormatConditionType.xlIconSets => new IconSetCondition(sheet, rule),
            XlFormatConditionType.xlTop10 => new Top10(sheet, rule),
            XlFormatConditionType.xlAboveAverageCondition => new AboveAverage(sheet, rule),
            XlFormatConditionType.xlUniqueValues => new UniqueValues(sheet, rule),
            _ => new FormatCondition(sheet, rule),
        };
    }

    private S.ConditionalFormattingRule Append(S.ConditionalFormattingRule rule)
    {
        var container = new S.ConditionalFormatting(rule);
        RuleStore.SetAreas(container, [.. _range.CellAreas]);
        RuleStore.Append(_range.Worksheet.Frame, container);
        _range.Worksheet.Workbook.Saved = false;
        return rule;
    }
}
