using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Filter of a worksheet or table.</summary>
public sealed class AutoFilter
{
    private readonly Worksheet _sheet;

    internal AutoFilter(Worksheet sheet, S.AutoFilter element)
    {
        _sheet = sheet;
        Element = element;
    }

    /// <summary>Filtered cells with the header.</summary>
    public Range Range => new(_sheet, [Area]);

    /// <summary>True when any column has criteria.</summary>
    public bool FilterMode => Element.Elements<S.FilterColumn>().Any(column => column.HasChildren);

    internal S.AutoFilter Element { get; }

    private CellArea Area => A1.Parse(Element.Reference!.Value!);

    /// <summary>Removes the criteria and shows all rows.</summary>
    public void ShowAllData()
    {
        Element.RemoveAllChildren();
        ApplyFilter();
    }

    /// <summary>Applies the criteria to the current data.</summary>
    public void ApplyFilter()
    {
        RowFilter.Apply(_sheet, Area, Element);
        _sheet.Workbook.Saved = false;
    }

    internal void SetCriteria(int field, XlAutoFilterOperator combination, object? criteria1, object? criteria2)
    {
        if (field < 1 || field > Area.ColumnCount)
        {
            throw new ArgumentOutOfRangeException(nameof(field), $"Field must be from 1 to {Area.ColumnCount}.");
        }

        var id = (uint)field - 1;
        Element.Elements<S.FilterColumn>().Where(column => column.ColumnId?.Value == id).ToList().ForEach(column => column.Remove());
        if (criteria1 is not null)
        {
            var column = new S.FilterColumn(RowFilter.CreateCriteria(_sheet, Area, field, combination, criteria1, criteria2)) { ColumnId = id };
            var next = Element.Elements<S.FilterColumn>().FirstOrDefault(item => item.ColumnId?.Value > id);
            if (next is not null)
            {
                next.InsertBeforeSelf(column);
            }
            else
            {
                Element.AddNext(column);
            }
        }

        ApplyFilter();
    }
}
