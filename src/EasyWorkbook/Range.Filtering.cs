using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

public sealed partial class Range
{
    /// <summary>
    /// Filters rows. Without arguments, adds or removes filter buttons. A single cell stands for the whole block of data,
    /// and a cell of a table for the table.
    /// </summary>
    /// <param name="Field">Column within the range, counting from 1.</param>
    /// <param name="Criteria1">For example <c>"Smith"</c>, <c>"&gt;100"</c>, <c>"&lt;&gt;"</c> (not empty), <c>"A*"</c>, or an
    /// array for <see cref="XlAutoFilterOperator.xlFilterValues"/>. When omitted, the field shows all rows.</param>
    /// <param name="Operator">How to combine criteria.</param>
    /// <param name="Criteria2">Second criterion for xlAnd and xlOr.</param>
    /// <exception cref="InvalidOperationException">A filtered column has formulas without results.</exception>
    public void AutoFilter(
        int? Field = null,
        object? Criteria1 = null,
        XlAutoFilterOperator Operator = XlAutoFilterOperator.xlAnd,
        object? Criteria2 = null)
    {
        RequireSingleArea();
        if (Worksheet.ListObjects.At(Row, Column) is { } table)
        {
            table.ShowAutoFilter = Field is not null || !table.ShowAutoFilter;
            Filter(table.AutoFilter);
            return;
        }

        if (Field is null)
        {
            var isShown = Worksheet.AutoFilterMode;
            Worksheet.AutoFilterMode = false;
            if (isShown)
            {
                return;
            }
        }

        Filter(Worksheet.AutoFilter ?? AddFilter());

        void Filter(AutoFilter? filter)
        {
            if (Field is { } field)
            {
                filter!.SetCriteria(field, Operator, Criteria1, Criteria2);
            }
        }
    }

    private AutoFilter AddFilter()
    {
        var area = FirstArea.CellCount == 1 ? CurrentRegion.FirstArea : FirstArea;
        area = Worksheet.Data.Bounds()?.Intersect(area) is { } used ? area with { Bottom = Math.Max(area.Top, used.Bottom), Right = Math.Min(area.Right, used.Right) } : area;
        Worksheet.Frame.GetOrAddChild<S.AutoFilter>().Reference = area.ToString();

        // Excel finds the filter by this hidden name.
        Worksheet.Names.Add(Worksheet.FilterName, new Range(Worksheet, [area])).Visible = false;
        return Worksheet.AutoFilter!;
    }
}
