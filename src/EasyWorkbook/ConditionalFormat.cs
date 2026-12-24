using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>What all conditional formats have in common.</summary>
public abstract class ConditionalFormat
{
    internal static readonly EnumMap<XlFormatConditionType, S.ConditionalFormatValues> Types = new(
        (XlFormatConditionType.xlExpression, S.ConditionalFormatValues.Expression),
        (XlFormatConditionType.xlCellValue, S.ConditionalFormatValues.CellIs),
        (XlFormatConditionType.xlColorScale, S.ConditionalFormatValues.ColorScale),
        (XlFormatConditionType.xlDatabar, S.ConditionalFormatValues.DataBar),
        (XlFormatConditionType.xlTop10, S.ConditionalFormatValues.Top10),
        (XlFormatConditionType.xlIconSets, S.ConditionalFormatValues.IconSet),
        (XlFormatConditionType.xlUniqueValues, S.ConditionalFormatValues.DuplicateValues),
        (XlFormatConditionType.xlUniqueValues, S.ConditionalFormatValues.UniqueValues),
        (XlFormatConditionType.xlTextString, S.ConditionalFormatValues.ContainsText),
        (XlFormatConditionType.xlTextString, S.ConditionalFormatValues.NotContainsText),
        (XlFormatConditionType.xlTextString, S.ConditionalFormatValues.BeginsWith),
        (XlFormatConditionType.xlTextString, S.ConditionalFormatValues.EndsWith),
        (XlFormatConditionType.xlBlanksCondition, S.ConditionalFormatValues.ContainsBlanks),
        (XlFormatConditionType.xlNoBlanksCondition, S.ConditionalFormatValues.NotContainsBlanks),
        (XlFormatConditionType.xlErrorsCondition, S.ConditionalFormatValues.ContainsErrors),
        (XlFormatConditionType.xlNoErrorsCondition, S.ConditionalFormatValues.NotContainsErrors),
        (XlFormatConditionType.xlAboveAverageCondition, S.ConditionalFormatValues.AboveAverage));

    private protected ConditionalFormat(Worksheet sheet, S.ConditionalFormattingRule rule)
    {
        Sheet = sheet;
        Rule = rule;
    }

    /// <summary>Kind of the condition.</summary>
    public XlFormatConditionType Type => Types.Read(Rule.Type?.Value);

    /// <summary>Order in which conditions are checked; 1 is the first.</summary>
    public int Priority => Rule.Priority?.Value ?? 0;

    /// <summary>Cells with the condition.</summary>
    public Range AppliesTo => new(Sheet, [.. RuleStore.AreasOf(Rule.Parent!)]);

    private protected Worksheet Sheet { get; }

    private protected S.ConditionalFormattingRule Rule { get; }

    /// <summary>Makes this the first condition to check.</summary>
    public void SetFirstPriority()
    {
        foreach (var rule in RuleStore.FormatRulesIn(Sheet.Frame).Where(rule => rule.Priority?.Value < Priority).ToList())
        {
            rule.Priority = rule.Priority!.Value + 1;
        }

        Rule.Priority = 1;
        Sheet.Workbook.Saved = false;
    }

    /// <summary>Removes the condition from all its cells.</summary>
    public void Delete()
    {
        var container = Rule.Parent!;
        Rule.Remove();
        if (!container.Elements<S.ConditionalFormattingRule>().Any())
        {
            container.Remove();
        }

        Sheet.Workbook.Saved = false;
    }

    private protected void MarkChanged() => Sheet.Workbook.Saved = false;
}

/// <summary>A condition that changes the look of cells.</summary>
public abstract class CellConditionalFormat : ConditionalFormat
{
    private protected CellConditionalFormat(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>When true, later conditions are not checked for cells that meet this one.</summary>
    public bool StopIfTrue
    {
        get => Rule.StopIfTrue?.Value ?? false;
        set
        {
            Rule.StopIfTrue = value ? true : null;
            MarkChanged();
        }
    }

    /// <summary>Font of cells that meet the condition. Excel does not allow a different font name or size.</summary>
    public Font Font => new(new FormatPart<S.Font>(
        Styles.Theme,
        () => [Format.Font ?? new S.Font()],
        change => ChangeFormat(format => change(format.Font ??= new S.Font()))));

    /// <summary>Fill of cells that meet the condition.</summary>
    public Interior Interior => new(new FormatPart<S.Fill>(
        Styles.Theme,
        () => [ToCellFill(Format.Fill)],
        change => ChangeFormat(format =>
        {
            var fill = ToCellFill(format.Fill);
            change(fill);
            format.Fill = ToRuleFill(fill);
        })));

    /// <summary>Borders of cells that meet the condition: xlEdgeLeft, xlEdgeTop, xlEdgeRight and xlEdgeBottom.</summary>
    public Borders Borders => new(index => index is XlBordersIndex.xlEdgeLeft or XlBordersIndex.xlEdgeTop
        or XlBordersIndex.xlEdgeRight or XlBordersIndex.xlEdgeBottom
        ? new Border([(
            new FormatPart<S.Border>(
                Styles.Theme,
                () => [Format.Border ?? new S.Border()],
                change => ChangeFormat(format => change(format.Border ??= new S.Border()))),
            index)])
        : null);

    /// <summary>Number format of cells that meet the condition, or an empty string when it is not changed.</summary>
    public string NumberFormat
    {
        get => Format.NumberingFormat?.FormatCode?.Value ?? string.Empty;
        set => ChangeFormat(format => format.NumberingFormat = string.IsNullOrEmpty(value)
            ? null
            : new S.NumberingFormat { NumberFormatId = Styles.IdOf(value), FormatCode = Styles.CodeOf(Styles.IdOf(value)) });
    }

    private StyleRegistry Styles => Sheet.Workbook.StyleRegistry;

    private S.DifferentialFormat Format => Styles.Differential(Rule.FormatId?.Value);

    /// <summary>Partial formats keep the color of a solid fill as the background, opposite to formats of cells.</summary>
    private static S.Fill ToCellFill(S.Fill? fill)
    {
        var result = (S.Fill?)fill?.CloneNode(true) ?? new S.Fill();
        if (result.PatternFill is { BackgroundColor: { } color } pattern
            && (pattern.PatternType is null || pattern.PatternType.Value == S.PatternValues.Solid))
        {
            pattern.PatternType = S.PatternValues.Solid;
            pattern.ForegroundColor = new S.ForegroundColor
            {
                Rgb = color.Rgb?.Value, Theme = color.Theme?.Value, Tint = color.Tint?.Value, Indexed = color.Indexed?.Value,
            };
        }

        return result;
    }

    private static S.Fill ToRuleFill(S.Fill fill)
    {
        if (fill.PatternFill is { ForegroundColor: { } color } pattern && pattern.PatternType?.Value == S.PatternValues.Solid)
        {
            pattern.PatternType = null;
            pattern.BackgroundColor = new S.BackgroundColor
            {
                Rgb = color.Rgb?.Value, Theme = color.Theme?.Value, Tint = color.Tint?.Value, Indexed = color.Indexed?.Value,
            };
            pattern.ForegroundColor = null;
        }

        return fill;
    }

    private void ChangeFormat(Action<S.DifferentialFormat> change)
    {
        Rule.FormatId = Styles.WithDifferential(Rule.FormatId?.Value, change);
        MarkChanged();
    }
}

/// <summary>A condition based on a value, formula, text, blanks or errors.</summary>
public sealed class FormatCondition : CellConditionalFormat
{
    internal static readonly EnumMap<XlFormatConditionOperator, S.ConditionalFormattingOperatorValues> Operators = new(
        (XlFormatConditionOperator.xlBetween, S.ConditionalFormattingOperatorValues.Between),
        (XlFormatConditionOperator.xlNotBetween, S.ConditionalFormattingOperatorValues.NotBetween),
        (XlFormatConditionOperator.xlEqual, S.ConditionalFormattingOperatorValues.Equal),
        (XlFormatConditionOperator.xlNotEqual, S.ConditionalFormattingOperatorValues.NotEqual),
        (XlFormatConditionOperator.xlGreater, S.ConditionalFormattingOperatorValues.GreaterThan),
        (XlFormatConditionOperator.xlLess, S.ConditionalFormattingOperatorValues.LessThan),
        (XlFormatConditionOperator.xlGreaterEqual, S.ConditionalFormattingOperatorValues.GreaterThanOrEqual),
        (XlFormatConditionOperator.xlLessEqual, S.ConditionalFormattingOperatorValues.LessThanOrEqual));

    internal FormatCondition(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>Comparison of a condition based on a value.</summary>
    public XlFormatConditionOperator Operator => Operators.Read(Rule.Operator?.Value);

    /// <summary>First value or formula.</summary>
    public string Formula1 => RuleStore.FromFormula(Rule.Elements<S.Formula>().FirstOrDefault()?.Text);

    /// <summary>Second value or formula.</summary>
    public string Formula2 => RuleStore.FromFormula(Rule.Elements<S.Formula>().ElementAtOrDefault(1)?.Text);

    /// <summary>Text of a condition based on text.</summary>
    public string Text => Rule.Text?.Value ?? string.Empty;
}

/// <summary>A condition for the highest or lowest values.</summary>
public sealed class Top10 : CellConditionalFormat
{
    internal Top10(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>Number of values, or the percentage.</summary>
    public int Rank
    {
        get => (int)(Rule.Rank?.Value ?? 10);
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value);
            Rule.Rank = (uint)value;
            MarkChanged();
        }
    }

    /// <summary>When true, <see cref="Rank"/> is a percentage.</summary>
    public bool Percent
    {
        get => Rule.Percent?.Value ?? false;
        set
        {
            Rule.Percent = value ? true : null;
            MarkChanged();
        }
    }

    /// <summary>Highest or lowest values.</summary>
    public XlTopBottom TopBottom
    {
        get => Rule.Bottom?.Value == true ? XlTopBottom.xlTop10Bottom : XlTopBottom.xlTop10Top;
        set
        {
            Rule.Bottom = value == XlTopBottom.xlTop10Bottom ? true : null;
            MarkChanged();
        }
    }
}

/// <summary>A condition for values above or below the average.</summary>
public sealed class AboveAverage : CellConditionalFormat
{
    internal AboveAverage(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>Which values meet the condition.</summary>
    public XlAboveBelow AboveBelow
    {
        get => (Rule.AboveAverage?.Value ?? true, Rule.EqualAverage?.Value ?? false) switch
        {
            (true, false) => XlAboveBelow.xlAboveAverage,
            (true, true) => XlAboveBelow.xlEqualAboveAverage,
            (false, false) => XlAboveBelow.xlBelowAverage,
            (false, true) => XlAboveBelow.xlEqualBelowAverage,
        };
        set
        {
            Rule.AboveAverage = value is XlAboveBelow.xlAboveAverage or XlAboveBelow.xlEqualAboveAverage ? null : false;
            Rule.EqualAverage = value is XlAboveBelow.xlEqualAboveAverage or XlAboveBelow.xlEqualBelowAverage ? true : null;
            MarkChanged();
        }
    }
}

/// <summary>A condition for unique or repeated values.</summary>
public sealed class UniqueValues : CellConditionalFormat
{
    internal UniqueValues(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>Unique or repeated values.</summary>
    public XlDupeUnique DupeUnique
    {
        get => Rule.Type?.Value == S.ConditionalFormatValues.UniqueValues ? XlDupeUnique.xlUnique : XlDupeUnique.xlDuplicate;
        set
        {
            Rule.Type = value == XlDupeUnique.xlUnique ? S.ConditionalFormatValues.UniqueValues : S.ConditionalFormatValues.DuplicateValues;
            MarkChanged();
        }
    }
}
