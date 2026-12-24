using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Pivots;

/// <summary>A column of the source or a calculated field.</summary>
internal sealed class PivotSourceField(PivotTable table, int index) : PivotField(table)
{
    private const string AllItems = "(All)";
    private const string SeveralItems = "(Multiple Items)";

    private static readonly EnumMap<XlPivotFieldOrientation, S.PivotTableAxisValues> Axes = new(
        (XlPivotFieldOrientation.xlRowField, S.PivotTableAxisValues.AxisRow),
        (XlPivotFieldOrientation.xlColumnField, S.PivotTableAxisValues.AxisColumn),
        (XlPivotFieldOrientation.xlPageField, S.PivotTableAxisValues.AxisPage));

    public int Index => index;

    public override string Name => Source.Name!.Value!;

    public override string SourceName => Name;

    public override string Caption
    {
        get => Element.Name?.Value ?? Name;
        set
        {
            Element.Name = value == Name ? null : value.ToAttribute();
            Table.MarkChanged();
        }
    }

    public override XlPivotFieldOrientation Orientation
    {
        get => Table.Layout.OrientationOf(index) is var axis && axis == XlPivotFieldOrientation.xlHidden && (Element.DataField?.Value ?? false)
            ? XlPivotFieldOrientation.xlDataField
            : axis;
        set
        {
            if (value == Orientation)
            {
                return;
            }

            if (value == XlPivotFieldOrientation.xlDataField)
            {
                Table.AddDataField(this);
                return;
            }

            Table.PivotCache.RequireWorksheetSource();
            if (value == XlPivotFieldOrientation.xlHidden)
            {
                Element.Axis = null;
                Element.Items = null;
                RemoveFilters();
                Table.ForgetReferences(index);
            }
            else if (IsCalculated)
            {
                throw new InvalidOperationException("A calculated field can be used only as values.");
            }
            else
            {
                Element.Axis = Axes[value];
                FillItems();
            }

            Table.Layout.Place(index, value);
            UpdateSelection();
        }
    }

    public override int Position
    {
        get => AxisFields.TakeWhile(field => field != index).Count() + 1;
        set
        {
            CheckPosition(value, AxisFields.Count);
            Table.Layout.Place(index, Table.Layout.OrientationOf(index), value - 1);
            Table.MarkChanged();
        }
    }

    public override PivotItems PivotItems => IsOnAxis ? new(this) : throw NotAvailable();

    public override PivotSubtotals Subtotals => IsCalculated ? throw NotAvailable() : new(this);

    public override string CurrentPage
    {
        get => (PageField.Item?.Value, DataItems.Any(item => item.Hidden?.Value ?? false)) switch
        {
            ({ } position, _) => PivotItems[(int)position + 1].Name,
            (_, true) => SeveralItems,
            _ => AllItems,
        };
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var page = PageField;
            uint? position = value.Equals(AllItems, StringComparison.OrdinalIgnoreCase) ? null : (uint)PivotItems[value].Position - 1;
            DataItems.ForEach(item => item.Hidden = null);
            page.Item = position;
            Element.MultipleItemSelectionAllowed = null;
            Table.MarkChanged();
        }
    }

    public override bool EnableMultiplePageItems
    {
        get => PageField is not null && (Element.MultipleItemSelectionAllowed?.Value ?? false);
        set
        {
            if (value)
            {
                AllowSeveralItems();
            }
            else
            {
                CurrentPage = AllItems;
            }

            Table.MarkChanged();
        }
    }

    public override string Formula
    {
        get => Source.Formula?.Value is { } formula ? "=" + formula : throw NotAvailable();
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            Source.Formula = IsCalculated ? value.TrimStart('=') : throw NotAvailable();
            Table.PivotCache.MarkChanged(isDataChanged: true);
        }
    }

    public bool HasSubtotal
    {
        get => Element.DefaultSubtotal?.Value ?? true;
        set
        {
            Element.DefaultSubtotal = value ? null : false;
            if (Element.Items is { } items)
            {
                UpdateSubtotalItem(items);
            }

            Table.MarkChanged();
        }
    }

    public IReadOnlyList<PivotValue> Values => Table.PivotCache.ItemsOf(index);

    /// <summary>Items without subtotals.</summary>
    public List<S.Item> DataItems =>
        Element.Items?.Elements<S.Item>().Where(item => item.ItemType is null || item.ItemType.Value == S.ItemValues.Data).ToList() ?? [];

    private S.CacheField Source => Table.PivotCache.Fields[index];

    private S.PivotField Element => (S.PivotField)Table.Definition.PivotFields!.ChildElements[index];

    private bool IsCalculated => PivotCache.IsCalculated(Source);

    private bool IsOnAxis => Table.Layout.OrientationOf(index) != XlPivotFieldOrientation.xlHidden;

    private IReadOnlyList<int> AxisFields => IsOnAxis ? Table.Layout.FieldsOn(Table.Layout.OrientationOf(index)) : throw NotAvailable();

    private S.PageField PageField => Table.Layout.PageFieldOf(index) ?? throw NotAvailable();

    public override void AutoSort(XlSortOrder Order, string Field)
    {
        ArgumentNullException.ThrowIfNull(Field);
        if (!IsOnAxis)
        {
            throw NotAvailable();
        }

        S.AutoSortScope? scope = null;
        if (!Field.Equals(Name, StringComparison.OrdinalIgnoreCase) && !Field.Equals(Caption, StringComparison.OrdinalIgnoreCase))
        {
            var position = (uint)Table.DataFields[Field].Position - 1;
            var reference = new S.PivotAreaReference(new S.FieldItem { Val = position })
            {
                Field = unchecked((uint)PivotLayout.ValuesField),
                Count = 1,
                Selected = false,
            };
            scope = new S.AutoSortScope(new S.PivotArea(new S.PivotAreaReferences(reference) { Count = 1 }) { DataOnly = false, Outline = false, FieldPosition = 0 });
        }

        Element.SortType = Order == XlSortOrder.xlDescending ? S.FieldSortValues.Descending : S.FieldSortValues.Ascending;
        Element.AutoSortScope = scope;
        Table.MarkChanged();
    }

    public override void ClearAllFilters()
    {
        if (!IsOnAxis)
        {
            throw NotAvailable();
        }

        DataItems.ForEach(item => item.Hidden = null);
        if (Table.Layout.PageFieldOf(index) is { } page)
        {
            page.Item = null;
        }

        RemoveFilters();
        Table.MarkChanged();
    }

    public void SetVisible(PivotItem target, bool isVisible)
    {
        if (isVisible == target.Visible)
        {
            return;
        }

        if (!isVisible && DataItems.TrueForAll(item => item == target.Element || (item.Hidden?.Value ?? false)))
        {
            throw new InvalidOperationException($"At least one item of the field '{Name}' must stay visible.");
        }

        target.Element.Hidden = isVisible ? null : true;
        UpdateSelection();
        Table.MarkChanged();
    }

    public void MoveItem(PivotItem target, int position)
    {
        var items = DataItems;
        CheckPosition(position, items.Count);
        var page = Table.Layout.PageFieldOf(index);
        var selected = page?.Item?.Value is { } current ? items[(int)current] : null;

        var container = Element.Items!;
        target.Element.Remove();
        container.InsertAt(target.Element, position - 1);
        if (selected is not null)
        {
            page!.Item = (uint)DataItems.IndexOf(selected);
        }

        Element.SortType = null;
        Element.AutoSortScope = null;
        Table.MarkChanged();
    }

    /// <summary>Adds items for values that were appended to the cache.</summary>
    public void AddItems(int firstIndex, IReadOnlyList<PivotValue> values)
    {
        if (DataItems.Count == 0)
        {
            return;
        }

        Append(values.Select((value, offset) => (value, (uint)(firstIndex + offset))));
    }

    /// <summary>Removes filters by label or value that were set in Excel.</summary>
    private void RemoveFilters()
    {
        if (Table.Definition.PivotFilters is not { } filters)
        {
            return;
        }

        foreach (var filter in filters.Elements<S.PivotFilter>().Where(item => item.Field?.Value == index).ToList())
        {
            filter.Remove();
        }

        filters.Count = (uint)filters.ChildElements.Count;
        if (!filters.HasChildren)
        {
            filters.Remove();
        }
    }

    private void FillItems()
    {
        if (DataItems.Count == 0)
        {
            Append(Values.Select((value, position) => (value, (uint)position)));
        }
    }

    private void Append(IEnumerable<(PivotValue Value, uint Index)> values)
    {
        var items = Element.Items ??= new S.Items();
        items.Elements<S.Item>().FirstOrDefault(item => item.ItemType?.Value == S.ItemValues.Default)?.Remove();
        var added = values.OrderBy(item => item.Value, PivotValue.Order).Select(item => new S.Item { Index = item.Index }).ToList();
        if (items.Elements<S.Item>().FirstOrDefault(item => item.ItemType is not null && item.ItemType.Value != S.ItemValues.Data) is { } subtotal)
        {
            added.ForEach(item => items.InsertBefore(item, subtotal));
        }
        else
        {
            items.Append(added);
        }

        UpdateSubtotalItem(items);
    }

    private void UpdateSubtotalItem(S.Items items)
    {
        var item = items.Elements<S.Item>().FirstOrDefault(item => item.ItemType?.Value == S.ItemValues.Default);
        if (!HasSubtotal)
        {
            item?.Remove();
        }
        else if (item is null)
        {
            items.InsertAt(new S.Item { ItemType = S.ItemValues.Default }, DataItems.Count);
        }

        items.Count = (uint)items.ChildElements.Count;
    }

    /// <summary>A filter with hidden items must allow selecting several of them, and then has no single selected item.</summary>
    private void UpdateSelection()
    {
        if (Table.Layout.PageFieldOf(index) is null)
        {
            Element.MultipleItemSelectionAllowed = null;
        }
        else if (DataItems.Exists(item => item.Hidden?.Value ?? false))
        {
            AllowSeveralItems();
        }
    }

    private void AllowSeveralItems()
    {
        PageField.Item = null;
        Element.MultipleItemSelectionAllowed = true;
    }
}
