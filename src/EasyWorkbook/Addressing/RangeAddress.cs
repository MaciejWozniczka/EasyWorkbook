using System.Text.RegularExpressions;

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

    /// <summary>A comma that is not inside a quoted sheet name or brackets.</summary>
    [GeneratedRegex(@",(?![^\[]*\])(?=(?:[^']*'[^']*')*[^']*$)")]
    private static partial Regex ListSeparator();

    [GeneratedRegex(@"^(?:'(?<sheet>(?:[^']|'')+)'|(?<sheet>[^'!]+))!(?<area>[^!]+)$")]
    private static partial Regex SheetReference();
}
