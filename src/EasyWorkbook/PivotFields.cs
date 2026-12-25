using EasyWorkbook.Pivots;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Fields of a pivot table.</summary>
public sealed class PivotFields : VbaNamedCollection<PivotField>
{
    private readonly Func<IReadOnlyList<PivotField>> _items;

    internal PivotFields(Func<IReadOnlyList<PivotField>> items) => _items = items;

    private protected override IReadOnlyList<PivotField> Items => _items();

    private protected override string NameOf(PivotField item) => item.Name;
}

/// <summary>
/// A field of a pivot table. Some members work only for fields used as values, others only for columns of the source.
/// </summary>
public abstract class PivotField
{
    private protected PivotField(PivotTable table) => Table = table;

    /// <summary>The name; for a field used as values, the one shown in the table.</summary>
    public abstract string Name { get; }

    /// <summary>Name of the column in the source.</summary>
    public abstract string SourceName { get; }

    /// <summary>Text shown in the table instead of the name.</summary>
    public abstract string Caption { get; set; }

    /// <summary>Place in the table: rows, columns, filters, values or none.</summary>
    public abstract XlPivotFieldOrientation Orientation { get; set; }

    /// <summary>Position among fields with the same orientation, counted from 1.</summary>
    public abstract int Position { get; set; }

    /// <summary>Calculation of a field used as values.</summary>
    public virtual XlConsolidationFunction Function
    {
        get => throw NotAvailable();
        set => throw NotAvailable();
    }

    /// <summary>Format of a field used as values.</summary>
    public virtual string NumberFormat
    {
        get => throw NotAvailable();
        set => throw NotAvailable();
    }

    /// <summary>How a field used as values is shown, for example as a percent of the total.</summary>
    public virtual XlPivotFieldCalculation Calculation
    {
        get => throw NotAvailable();
        set => throw NotAvailable();
    }

    /// <summary>Items of a field placed in rows, columns or filters.</summary>
    public virtual PivotItems PivotItems => throw NotAvailable();

    /// <summary>Subtotals: <c>Subtotals[1] = false</c> hides the automatic subtotal.</summary>
    public virtual PivotSubtotals Subtotals => throw NotAvailable();

    /// <summary>Name of the item selected in a filter, or "(All)".</summary>
    public virtual string CurrentPage
    {
        get => throw NotAvailable();
        set => throw NotAvailable();
    }

    /// <summary>Lets the user select several items of a filter.</summary>
    public virtual bool EnableMultiplePageItems
    {
        get => throw NotAvailable();
        set => throw NotAvailable();
    }

    /// <summary>Formula of a calculated field.</summary>
    public virtual string Formula
    {
        get => throw NotAvailable();
        set => throw NotAvailable();
    }

    internal PivotTable Table { get; }

    /// <summary>Keeps items sorted.</summary>
    /// <param name="Order">Direction.</param>
    /// <param name="Field">Name of this field to sort by labels, or of a field used as values to sort by results.</param>
    public virtual void AutoSort(XlSortOrder Order, string Field) => throw NotAvailable();

    /// <summary>Shows all items.</summary>
    public virtual void ClearAllFilters() => throw NotAvailable();

    private protected InvalidOperationException NotAvailable() => new($"This member is not available for the field '{Name}' in its current place.");

    private protected void CheckPosition(int value, int count)
    {
        if (value < 1 || value > count)
        {
            throw new ArgumentOutOfRangeException(nameof(value), $"Position must be from 1 to {count}.");
        }
    }
}

/// <summary>Subtotals of a pivot field.</summary>
public sealed class PivotSubtotals
{
    private readonly PivotSourceField _field;

    internal PivotSubtotals(PivotSourceField field) => _field = field;

    /// <summary>Shows a subtotal.</summary>
    /// <param name="Index">Only 1, the automatic subtotal, is supported.</param>
    public bool this[int Index]
    {
        get
        {
            Check(Index);
            return _field.HasSubtotal;
        }

        set
        {
            Check(Index);
            _field.HasSubtotal = value;
        }
    }

    private static void Check(int index)
    {
        if (index != 1)
        {
            throw new ArgumentOutOfRangeException(nameof(index), "Only the automatic subtotal, with index 1, is supported.");
        }
    }
}

/// <summary>Items of a pivot field: its distinct values.</summary>
public sealed class PivotItems : VbaNamedCollection<PivotItem>
{
    private readonly PivotSourceField _field;

    internal PivotItems(PivotSourceField field) => _field = field;

    private protected override IReadOnlyList<PivotItem> Items
    {
        get
        {
            var values = _field.Values;
            return _field.DataItems.Select(item => new PivotItem(_field, item, values[(int)(item.Index?.Value ?? 0)])).ToList();
        }
    }

    private protected override string NameOf(PivotItem item) => item.Name;
}

/// <summary>An item of a pivot field.</summary>
public sealed class PivotItem
{
    private readonly PivotSourceField _field;
    private readonly PivotValue _value;

    internal PivotItem(PivotSourceField field, S.Item element, PivotValue value)
    {
        _field = field;
        Element = element;
        _value = value;
    }

    /// <summary>
    /// Text shown in the table. Numbers and dates are written as in the current culture, an empty cell is "(blank)".
    /// </summary>
    public string Name
    {
        get => Element.ItemName?.Value ?? _value.Name;
        set
        {
            Element.ItemName = value.ToAttribute();
            _field.Table.MarkChanged();
        }
    }

    /// <summary>The value from the source, regardless of the name given in the table.</summary>
    public string SourceName => _value.Name;

    /// <summary>Shows the item. At least one item must stay visible.</summary>
    public bool Visible
    {
        get => !(Element.Hidden?.Value ?? false);
        set => _field.SetVisible(this, value);
    }

    /// <summary>Shows the details below the item.</summary>
    public bool ShowDetail
    {
        // The library calls it HideDetails, but in the file it is "show details".
        get => Element.HideDetails?.Value ?? true;
        set
        {
            Element.HideDetails = value ? null : false;
            _field.Table.MarkChanged();
        }
    }

    /// <summary>Position among the items, counted from 1. Changing it turns off automatic sorting.</summary>
    public int Position
    {
        get => _field.DataItems.TakeWhile(item => item != Element).Count() + 1;
        set => _field.MoveItem(this, value);
    }

    internal S.Item Element { get; }
}
