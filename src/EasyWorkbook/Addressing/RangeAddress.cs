using System.Text.RegularExpressions;
using EasyWorkbook.Formulas;

namespace EasyWorkbook.Addressing;

/// <summary>Turns the text accepted by <c>Range[...]</c> into a range.</summary>
internal static partial class RangeAddress
{
    public static Range Resolve(Worksheet sheet, string address)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(address);
        var areas = new List<CellArea>();
        foreach (var part in ListSeparator().Split(address))
        {
            var text = part.Trim();
            var reference = SheetReference().Match(text);
            if (reference.Success)
            {
                var name = reference.Groups["sheet"].Value.Replace("''", "'");
                if (!name.Equals(sheet.Name, StringComparison.OrdinalIgnoreCase))
                {
                    throw new ArgumentException($"'{address}' refers to another sheet. Use Worksheets[\"{name}\"].Range instead.");
                }

                text = reference.Groups["area"].Value;
            }

            if (A1.TryParse(text, out var area))
            {
                areas.Add(area);
                continue;
            }

            if (ListObjects.FindRange(sheet.Workbook, text) is { } tableRange && tableRange.Worksheet == sheet)
            {
                areas.AddRange(tableRange.CellAreas);
                continue;
            }

            var target = (sheet.Names.Find(text) ?? sheet.Workbook.Names.Find(text))?.TryGetRange();
            if (target is null || target.Worksheet != sheet)
            {
                throw new ArgumentException($"'{text}' is not a cell reference or a name on sheet '{sheet.Name}'.");
            }

            areas.AddRange(target.CellAreas);
        }

        return new Range(sheet, [.. areas]);
    }

    /// <summary>Returns the cells a formula points at, or null when it is more than a reference with a sheet name.</summary>
    public static Range? FromFormula(Workbook workbook, string formula)
    {
        Worksheet? sheet = null;
        var areas = new List<CellArea>();
        var isRange = true;
        var rest = FormulaText.Rewrite(formula, reference =>
        {
            var target = reference.Sheet is null || reference.IsExternal ? null : workbook.Worksheets.Find(reference.Sheet);
            if (target is null || reference.Area is not { } area || (sheet is not null && sheet != target))
            {
                isRange = false;
                return reference;
            }

            sheet = target;
            areas.Add(area);
            return reference with { Sheet = null, First = null, Last = null };
        });
        return isRange && sheet is not null && rest.All(character => character is ',' or '(' or ')')
            ? new Range(sheet, [.. areas])
            : null;
    }

    /// <summary>Resolves an address with a sheet name, such as "Data!A1:D20" or "Data!R1C1:R20C4" from the macro recorder.</summary>
    public static Range FromText(Workbook workbook, string address) =>
        FromFormula(workbook, address)
        ?? FromFormula(workbook, FormulaText.FromR1C1(address, row: 1, column: 1))
        ?? throw new ArgumentException($"'{address}' is not an address with the name of a sheet in this workbook.");

    /// <summary>A comma that is not inside a quoted sheet name or brackets.</summary>
    [GeneratedRegex(@",(?![^\[]*\])(?=(?:[^']*'[^']*')*[^']*$)")]
    private static partial Regex ListSeparator();

    [GeneratedRegex(@"^(?:'(?<sheet>(?:[^']|'')+)'|(?<sheet>[^'!]+))!(?<area>[^!]+)$")]
    private static partial Regex SheetReference();
}
