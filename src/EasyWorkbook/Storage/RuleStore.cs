using System.Globalization;
using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

namespace EasyWorkbook.Storage;

/// <summary>
/// What conditional formats and data validations have in common: a list of areas, and formulas relative to the first
/// cell. Rules that need Excel 2010 are stored separately, in extensions of the worksheet.
/// </summary>
internal static class RuleStore
{
    public static List<CellArea> AreasOf(OpenXmlElement rule) => AreaList.Parse(rule switch
    {
        S.ConditionalFormatting item => item.SequenceOfReferences?.InnerText,
        S.DataValidation item => item.SequenceOfReferences?.InnerText,
        _ => rule.GetFirstChild<Xm.ReferenceSequence>()?.Text,
    });

    /// <summary>Changes the areas of a rule; a rule without any is removed.</summary>
    public static void SetAreas(OpenXmlElement rule, List<CellArea> areas)
    {
        if (areas.Count == 0)
        {
            Remove(rule);
            return;
        }

        var references = new ListValue<StringValue>(areas.Select(area => new StringValue(area.ToString())));
        switch (rule)
        {
            case S.ConditionalFormatting item:
                item.SequenceOfReferences = references;
                break;
            case S.DataValidation item:
                item.SequenceOfReferences = references;
                break;
            default:
                rule.GetFirstChild<Xm.ReferenceSequence>()!.Text = AreaList.Format(areas);
                break;
        }
    }

    /// <summary>Adds a rule. New conditional formats are checked after the existing ones.</summary>
    public static void Append(S.Worksheet frame, OpenXmlElement rule)
    {
        if (rule is S.ConditionalFormatting format)
        {
            var priority = FormatRulesIn(frame).Select(item => item.Priority?.Value ?? 0).DefaultIfEmpty().Max();
            foreach (var item in rule.Elements<S.ConditionalFormattingRule>())
            {
                item.Priority = ++priority;
            }

            frame.AddNext(format);
            return;
        }

        var container = frame.GetOrAddChild<S.DataValidations>();
        container.Append(rule);
        container.Count = (uint)container.ChildElements.Count;
    }

    public static IEnumerable<S.ConditionalFormattingRule> FormatRulesIn(S.Worksheet frame) =>
        frame.Elements<S.ConditionalFormatting>().SelectMany(item => item.Elements<S.ConditionalFormattingRule>());

    /// <summary>Removes conditional formats from cells.</summary>
    public static void ClearFormats(S.Worksheet frame, IReadOnlyCollection<CellArea> cells) =>
        Clear(FormatsIn(frame), cells);

    /// <summary>Removes data validation from cells.</summary>
    public static void ClearValidations(S.Worksheet frame, IReadOnlyCollection<CellArea> cells) =>
        Clear(ValidationsIn(frame), cells);

    /// <summary>Cells with conditional formats.</summary>
    public static IEnumerable<CellArea> FormatAreasIn(S.Worksheet frame) => FormatsIn(frame).SelectMany(AreasOf);

    /// <summary>Cells with data validation.</summary>
    public static IEnumerable<CellArea> ValidationAreasIn(S.Worksheet frame) => ValidationsIn(frame).SelectMany(AreasOf);

    /// <summary>
    /// Text of a formula stored in a rule. Numbers and dates may be given directly; text that is not a formula is
    /// compared as text.
    /// </summary>
    public static string ToFormula(Workbook workbook, object value)
    {
        if (value is string { Length: > 1 } formula && formula[0] == '=')
        {
            FormulaText.Check(formula[1..]);
        }

        return Encode(workbook, value);
    }

    private static string Encode(Workbook workbook, object value) => value switch
    {
        DateTime date => ToText(workbook.ToSerial(date)),
        bool flag => flag ? "TRUE" : "FALSE",
        string { Length: > 1 } text when text[0] == '=' => FutureFunctions.AddPrefixes(text[1..]),
        string text => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ? text : Quote(text),
        _ => ToText(value),
    };

    /// <summary>The opposite of <see cref="ToFormula"/>, with a leading equals sign for anything but numbers.</summary>
    public static string FromFormula(string? text) =>
        text is null ? string.Empty
        : double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ? text
        : "=" + FutureFunctions.RemovePrefixes(text);

    public static string Quote(string text) => $"\"{text.Replace("\"", "\"\"")}\"";

    private static List<OpenXmlElement> FormatsIn(S.Worksheet frame) =>
        [.. frame.Elements<S.ConditionalFormatting>(), .. frame.Descendants<X14.ConditionalFormatting>()];

    private static List<OpenXmlElement> ValidationsIn(S.Worksheet frame) =>
        [.. frame.Descendants<S.DataValidation>(), .. frame.Descendants<X14.DataValidation>()];

    private static string ToText(object value) => Convert.ToString(value, CultureInfo.InvariantCulture)!;

    private static void Clear(List<OpenXmlElement> rules, IReadOnlyCollection<CellArea> cells)
    {
        foreach (var rule in rules)
        {
            var areas = AreasOf(rule);
            if (AreaList.Overlap(areas, cells))
            {
                SetAreas(rule, AreaList.Subtract(areas, cells));
            }
        }
    }

    /// <summary>Removes the rule with containers that would be left empty, which the schema does not allow.</summary>
    private static void Remove(OpenXmlElement rule)
    {
        var parent = rule.Parent;
        rule.Remove();
        if (parent is S.DataValidations validations)
        {
            validations.Count = (uint)validations.ChildElements.Count;
        }

        while (parent is not (null or S.Worksheet) && !parent.HasChildren)
        {
            var empty = parent;
            parent = empty.Parent;
            empty.Remove();
        }
    }
}
