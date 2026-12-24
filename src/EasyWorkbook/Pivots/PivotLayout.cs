using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Pivots;

/// <summary>Order of fields in rows, columns and filters of a pivot table, and the place it takes on the sheet.</summary>
internal sealed class PivotLayout(S.PivotTableDefinition definition)
{
    /// <summary>Stands for the names of values when a table has several of them.</summary>
    public const int ValuesField = -2;

    private static readonly XlPivotFieldOrientation[] Axes =
        [XlPivotFieldOrientation.xlRowField, XlPivotFieldOrientation.xlColumnField, XlPivotFieldOrientation.xlPageField];

    public int DataFieldCount => definition.DataFields?.ChildElements.Count ?? 0;

    /// <summary>Numbers of fields on an axis, in order.</summary>
    public IReadOnlyList<int> FieldsOn(XlPivotFieldOrientation axis) => Container(axis)?.ChildElements.Select(NumberOf).ToList() ?? [];

    public XlPivotFieldOrientation OrientationOf(int field) =>
        Axes.FirstOrDefault(axis => FieldsOn(axis).Contains(field), XlPivotFieldOrientation.xlHidden);

    public S.PageField? PageFieldOf(int field) => definition.PageFields?.Elements<S.PageField>().FirstOrDefault(item => NumberOf(item) == field);

    /// <summary>Places a field at a position counted from 0, at the end by default, or removes it.</summary>
    public void Place(int field, XlPivotFieldOrientation axis, int position = int.MaxValue)
    {
        var entry = Axes.Select(Container).SelectMany(container => container?.ChildElements.ToList() ?? []).FirstOrDefault(item => NumberOf(item) == field);
        var previous = (OpenXmlCompositeElement?)entry?.Parent;
        entry?.Remove();
        if (axis != XlPivotFieldOrientation.xlHidden)
        {
            var container = GetOrAddContainer(axis);
            var isPage = axis == XlPivotFieldOrientation.xlPageField;
            entry = entry is S.PageField == isPage && entry is not null ? entry
                : isPage ? new S.PageField { Field = field, Hierarchy = -1 }
                : new S.Field { Index = field };
            container.InsertAt(entry, Math.Clamp(position, 0, container.ChildElements.Count));
            SetCount(container);
        }

        if (previous is not null)
        {
            SetCount(previous);
            if (!previous.HasChildren)
            {
                previous.Remove();
            }
        }

        Update();
    }

    /// <summary>Adds the field with names of values when there are several, removes it otherwise and updates the location.</summary>
    public void Update()
    {
        var needsValues = DataFieldCount > 1;
        var isOnRows = definition.DataOnRows?.Value ?? false;
        var orientation = OrientationOf(ValuesField);
        if (needsValues != (orientation != XlPivotFieldOrientation.xlHidden))
        {
            Place(ValuesField, !needsValues ? XlPivotFieldOrientation.xlHidden
                : isOnRows ? XlPivotFieldOrientation.xlRowField
                : XlPivotFieldOrientation.xlColumnField);
            return;
        }

        var axis = FieldsOn(orientation);
        var position = axis.TakeWhile(field => field != ValuesField).Count();
        definition.DataPosition = needsValues && position < axis.Count - 1 ? (uint)position : null;

        // Excel writes these lists when it fills the table.
        definition.RowItems = null;
        definition.ColumnItems = null;
        UpdateLocation();
    }

    private static int NumberOf(OpenXmlElement entry) => entry is S.PageField page ? page.Field!.Value : ((S.Field)entry).Index!.Value;

    private static void SetCount(OpenXmlCompositeElement container)
    {
        var count = (uint)container.ChildElements.Count;
        switch (container)
        {
            case S.RowFields rows:
                rows.Count = count;
                break;
            case S.ColumnFields columns:
                columns.Count = count;
                break;
            case S.PageFields pages:
                pages.Count = count;
                break;
        }
    }

    private OpenXmlCompositeElement? Container(XlPivotFieldOrientation axis) => axis switch
    {
        XlPivotFieldOrientation.xlRowField => definition.RowFields,
        XlPivotFieldOrientation.xlColumnField => definition.ColumnFields,
        XlPivotFieldOrientation.xlPageField => definition.PageFields,
        _ => null,
    };

    private OpenXmlCompositeElement GetOrAddContainer(XlPivotFieldOrientation axis) => axis switch
    {
        XlPivotFieldOrientation.xlRowField => definition.GetOrAddChild<S.RowFields>(),
        XlPivotFieldOrientation.xlColumnField => definition.GetOrAddChild<S.ColumnFields>(),
        _ => definition.GetOrAddChild<S.PageFields>(),
    };

    /// <summary>
    /// The number of rows is known only after Excel fills the table, so the area is the smallest one with the right shape. It
    /// never shrinks, so that Excel clears everything the table filled before.
    /// </summary>
    private void UpdateLocation()
    {
        var rows = FieldsOn(XlPivotFieldOrientation.xlRowField);
        var columns = FieldsOn(XlPivotFieldOrientation.xlColumnField);
        var pages = FieldsOn(XlPivotFieldOrientation.xlPageField).Count;
        var isEmpty = rows.Count + columns.Count + DataFieldCount == 0;
        var hasOnlyValues = columns is [ValuesField];

        // In the compact layout a field shares the column with the one before it.
        var labelColumns = rows.Count == 0 ? 0 : 1 + rows.Take(rows.Count - 1).Count(field => !IsCompact(field));
        var firstDataRow = isEmpty ? 0 : hasOnlyValues ? 1 : 1 + columns.Count;
        var width = isEmpty ? 3 : Math.Max(1, labelColumns + (hasOnlyValues ? DataFieldCount : columns.Count + DataFieldCount > 0 ? 1 : 0));
        var height = isEmpty ? 18 : firstDataRow + 2;

        var location = definition.Location!;
        var area = A1.Parse(location.Reference!.Value!);
        var top = pages > 0 ? Math.Max(area.Top, pages + 2) : area.Top;
        location.Reference = new CellArea(
            top,
            area.Left,
            Math.Min(CellArea.MaxRow, top + Math.Max(height, area.RowCount) - 1),
            Math.Min(CellArea.MaxColumn, area.Left + Math.Max(width, area.ColumnCount) - 1)).ToString();
        location.FirstHeaderRow = isEmpty || hasOnlyValues ? 0u : 1u;
        location.FirstDataRow = (uint)firstDataRow;
        location.FirstDataColumn = (uint)labelColumns;
        location.RowPageCount = pages > 0 ? (uint)pages : null;
        location.ColumnsPerPage = pages > 0 ? 1u : null;
    }

    private bool IsCompact(int field) => field == ValuesField
        ? definition.Compact?.Value ?? true
        : ((S.PivotField)definition.PivotFields!.ChildElements[field]).Compact?.Value ?? true;
}
