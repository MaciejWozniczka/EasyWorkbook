using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

public sealed partial class Worksheet
{
    internal const string FilterName = "_xlnm._FilterDatabase";

    /// <summary>The filter of the sheet, or null when there is none. Tables have their own filters.</summary>
    public AutoFilter? AutoFilter => Frame.GetFirstChild<S.AutoFilter>() is { } element ? new AutoFilter(this, element) : null;

    /// <summary>True when the sheet shows filter buttons. Setting it to false removes the filter and shows all rows.</summary>
    public bool AutoFilterMode
    {
        get => AutoFilter is not null;
        set
        {
            if (value)
            {
                throw new ArgumentException("Use Range.AutoFilter to add a filter.");
            }

            if (AutoFilter is { } filter)
            {
                filter.ShowAllData();
                filter.Element.Remove();
                Names.Find(FilterName)?.Delete();
            }
        }
    }

    /// <summary>True when the filter of the sheet hides rows.</summary>
    public bool FilterMode => AutoFilter?.FilterMode ?? false;

    /// <summary>Removes filter criteria and shows all rows.</summary>
    public void ShowAllData() => AutoFilter?.ShowAllData();

    /// <summary>Cells with filter buttons, which take space next to the text.</summary>
    internal List<CellArea> FilterHeaders() => ListObjects.Select(table => table.AutoFilter).Append(AutoFilter)
        .OfType<AutoFilter>()
        .Select(filter => filter.Range.FirstArea with { Bottom = filter.Range.Row })
        .ToList();
}
