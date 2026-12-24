using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using EasyWorkbook.Pivots;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Pivot tables of a worksheet.</summary>
public sealed class PivotTables : VbaNamedCollection<PivotTable>
{
    private readonly Worksheet _sheet;

    internal PivotTables(Worksheet sheet) => _sheet = sheet;

    private protected override IReadOnlyList<PivotTable> Items => _sheet.Part.PivotTableParts.Select(part => new PivotTable(_sheet, part)).ToList();

    internal PivotTable Add(PivotCache cache, Range destination, string? name)
    {
        if (name is null)
        {
            var taken = _sheet.Workbook.Worksheets.SelectMany(sheet => sheet.PivotTables).Select(table => table.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            name = Enumerable.Range(1, int.MaxValue).Select(number => $"PivotTable{number}").First(candidate => !taken.Contains(candidate));
        }

        RequireFreeName(name);
        var fields = cache.Fields;
        var part = _sheet.Part.AddNewPart<PivotTablePart>();
        part.AddPart(cache.Part);
        part.PivotTableDefinition = new S.PivotTableDefinition(
            new S.Location { Reference = CellArea.Cell(destination.Row, destination.Column).ToString(), FirstHeaderRow = 0, FirstDataRow = 0, FirstDataColumn = 0 },
            new S.PivotFields { Count = 0 },
            new S.PivotTableStyle
            {
                Name = "PivotStyleLight16",
                ShowRowHeaders = true,
                ShowColumnHeaders = true,
                ShowRowStripes = false,
                ShowColumnStripes = false,
                ShowLastColumn = true,
            })
        {
            Name = name,
            CacheId = _sheet.Workbook.PivotCaches.IdOf(cache.Part),
            ApplyNumberFormats = false,
            ApplyBorderFormats = false,
            ApplyFontFormats = false,
            ApplyPatternFormats = false,
            ApplyAlignmentFormats = false,
            ApplyWidthHeightFormats = true,
            DataCaption = "Values",
            UpdatedVersion = PivotCache.Version,
            MinRefreshableVersion = 3,
            UseAutoFormatting = true,
            ItemPrintTitles = true,
            CreatedVersion = PivotCache.Version,
            Indent = 0,
            Outline = true,
            OutlineData = true,
            MultipleFieldFilters = false,
        };
        var table = new PivotTable(_sheet, part);
        foreach (var field in fields)
        {
            table.AppendField(field);
        }

        table.MarkChanged();
        return table;
    }

    internal void RequireFreeName(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (Find(name) is not null)
        {
            throw new ArgumentException($"The sheet already has a pivot table named '{name}'.");
        }
    }

    /// <summary>Deletes tables that lie entirely in the area.</summary>
    internal void DeleteIn(CellArea area)
    {
        foreach (var table in this.Where(table => area.Contains(table.TableRange2.FirstArea)))
        {
            table.Delete();
        }
    }

    private protected override string NameOf(PivotTable item) => item.Name;
}

/// <summary>
/// A pivot table. Excel fills it with results when the file is opened, so its cells are empty or show previous results until then.
/// </summary>
public sealed class PivotTable
{
    private readonly PivotTablePart _part;

    internal PivotTable(Worksheet sheet, PivotTablePart part)
    {
        Worksheet = sheet;
        _part = part;
    }

    /// <summary>Name of the table.</summary>
    public string Name
    {
        get => Definition.Name?.Value ?? string.Empty;
        set
        {
            if (!string.Equals(value, Name, StringComparison.OrdinalIgnoreCase))
            {
                Worksheet.PivotTables.RequireFreeName(value);
            }

            Definition.Name = value;
            Worksheet.Workbook.Saved = false;
        }
    }

    /// <summary>The source of the table.</summary>
    public PivotCache PivotCache => new(
        Worksheet.Workbook, _part.PivotTableCacheDefinitionPart ?? throw new InvalidDataException($"The pivot table '{Name}' has no cache."));

    /// <summary>Same as <see cref="PivotCache.SourceData"/>.</summary>
    public object SourceData
    {
        get => PivotCache.SourceData;
        set => PivotCache.SourceData = value;
    }

    /// <summary>All fields: columns of the source, then calculated fields, then fields used as values.</summary>
    public PivotFields PivotFields => new(() => [.. SourceFields, .. DataFields]);

    /// <summary>Fields in rows, in order.</summary>
    public PivotFields RowFields => FieldsOn(XlPivotFieldOrientation.xlRowField);

    /// <summary>Fields in columns, in order.</summary>
    public PivotFields ColumnFields => FieldsOn(XlPivotFieldOrientation.xlColumnField);

    /// <summary>Fields used as filters above the table, in order.</summary>
    public PivotFields PageFields => FieldsOn(XlPivotFieldOrientation.xlPageField);

    /// <summary>Fields used as values, in order.</summary>
    public PivotFields DataFields => new(() => Definition.DataFields?.Elements<S.DataField>().Select(field => (PivotField)new PivotDataField(this, field)).ToList() ?? []);

    /// <summary>
    /// Names of values, which act as a field when there are several. Set its Orientation to
    /// <see cref="XlPivotFieldOrientation.xlRowField"/> to show values below each other.
    /// </summary>
    public PivotField DataPivotField => new PivotValuesField(this);

    /// <summary>Fields calculated from other fields.</summary>
    public CalculatedFields CalculatedFields => new(this);

    /// <summary>The table without its filters. Its size is known after Excel has filled the table.</summary>
    public Range TableRange1 => new(Worksheet, [A1.Parse(Definition.Location!.Reference!.Value!)]);

    /// <summary>The table with its filters. <c>TableRange2.Clear()</c> deletes the table.</summary>
    public Range TableRange2
    {
        get
        {
            var area = TableRange1.FirstArea;
            var filters = (int)(Definition.Location!.RowPageCount?.Value ?? 0);
            return filters == 0 ? TableRange1 : new Range(Worksheet, [area with { Top = Math.Max(1, area.Top - filters - 1) }]);
        }
    }

    /// <summary>Shows totals in the last row.</summary>
    public bool ColumnGrand
    {
        get => Definition.ColumnGrandTotals?.Value ?? true;
        set => Change(() => Definition.ColumnGrandTotals = value ? null : false);
    }

    /// <summary>Shows totals in the last column.</summary>
    public bool RowGrand
    {
        get => Definition.RowGrandTotals?.Value ?? true;
        set => Change(() => Definition.RowGrandTotals = value ? null : false);
    }

    /// <summary>Label of the totals, or null for the default one.</summary>
    public string? GrandTotalName
    {
        get => Definition.GrandTotalCaption?.Value;
        set => Change(() => Definition.GrandTotalCaption = value.ToAttribute());
    }

    /// <summary>Header of the row fields in the compact layout, or null for the default one.</summary>
    public string? CompactLayoutRowHeader
    {
        get => Definition.RowHeaderCaption?.Value;
        set => Change(() => Definition.RowHeaderCaption = value.ToAttribute());
    }

    /// <summary>Header of the column fields in the compact layout, or null for the default one.</summary>
    public string? CompactLayoutColumnHeader
    {
        get => Definition.ColumnHeaderCaption?.Value;
        set => Change(() => Definition.ColumnHeaderCaption = value.ToAttribute());
    }

    /// <summary>Text shown for empty results, or null for none.</summary>
    public string? NullString
    {
        get => Definition.MissingCaption?.Value;
        set => Change(() => Definition.MissingCaption = value.ToAttribute());
    }

    /// <summary>Fits column widths to the contents when the table is refreshed.</summary>
    public bool HasAutoFormat
    {
        get => Definition.UseAutoFormatting?.Value ?? false;
        set => Change(() => Definition.UseAutoFormatting = value);
    }

    /// <summary>Name of a style such as <c>PivotStyleMedium9</c>, or an empty string for none.</summary>
    public string TableStyle2
    {
        get => Style.Name?.Value ?? string.Empty;
        set => ChangeStyle(style => style.Name = value.ToAttribute());
    }

    /// <summary>Applies the style to row headers.</summary>
    public bool ShowTableStyleRowHeaders
    {
        get => Style.ShowRowHeaders?.Value ?? false;
        set => ChangeStyle(style => style.ShowRowHeaders = value);
    }

    /// <summary>Applies the style to column headers.</summary>
    public bool ShowTableStyleColumnHeaders
    {
        get => Style.ShowColumnHeaders?.Value ?? false;
        set => ChangeStyle(style => style.ShowColumnHeaders = value);
    }

    /// <summary>Shows banded rows.</summary>
    public bool ShowTableStyleRowStripes
    {
        get => Style.ShowRowStripes?.Value ?? false;
        set => ChangeStyle(style => style.ShowRowStripes = value);
    }

    /// <summary>Shows banded columns.</summary>
    public bool ShowTableStyleColumnStripes
    {
        get => Style.ShowColumnStripes?.Value ?? false;
        set => ChangeStyle(style => style.ShowColumnStripes = value);
    }

    internal Worksheet Worksheet { get; }

    internal S.PivotTableDefinition Definition => _part.PivotTableDefinition!;

    internal PivotLayout Layout => new(Definition);

    private S.PivotTableStyle Style => Definition.GetOrAddChild<S.PivotTableStyle>();

    private IEnumerable<PivotField> SourceFields => PivotCache.Fields.Select((_, index) => new PivotSourceField(this, index));

    /// <summary>Adds a field to values.</summary>
    /// <param name="Field">A field from <see cref="PivotFields"/>.</param>
    /// <param name="Caption">Name shown in the table; by default one such as "Sum of Cost". It must differ from names of fields.</param>
    /// <param name="Function">Calculation; by default a sum for numbers and a count for other values.</param>
    public PivotField AddDataField(PivotField Field, string? Caption = null, XlConsolidationFunction? Function = null)
    {
        if (Field is not PivotSourceField { Index: var index } || Field.Table._part != _part)
        {
            throw new ArgumentException("Give a field from PivotFields of the same pivot table.");
        }

        PivotCache.RequireWorksheetSource();
        var function = Function ?? (PivotCache.IsNumeric(index) ? XlConsolidationFunction.xlSum : XlConsolidationFunction.xlCount);
        var element = new S.DataField { Field = (uint)index, Subtotal = PivotDataField.ToAttribute(function), BaseField = 0, BaseItem = 0 };
        if (Caption is null)
        {
            var name = $"{PivotDataField.LabelOf(function)} of {Field.Name}";
            element.Name = IsNameUsed(name)
                ? Enumerable.Range(2, int.MaxValue - 2).Select(number => name + number).First(candidate => !IsNameUsed(candidate))
                : name;
        }
        else
        {
            RequireFreeFieldName(Caption);
            element.Name = Caption;
        }

        var fields = Definition.GetOrAddChild<S.DataFields>();
        fields.Append(element);
        ((S.PivotField)Definition.PivotFields!.ChildElements[index]).DataField = true;
        UpdateDataFields();
        return new PivotDataField(this, element);
    }

    /// <summary>Changes the layout of all row fields.</summary>
    /// <param name="RowLayout">The layout.</param>
    public void RowAxisLayout(XlLayoutRowType RowLayout)
    {
        bool? isCompact = RowLayout == XlLayoutRowType.xlCompactRow ? null : false;
        var isTabular = RowLayout == XlLayoutRowType.xlTabularRow;
        (Definition.Compact, Definition.CompactData) = (isCompact, isCompact);
        bool? isOutline = isTabular ? null : true;
        (Definition.Outline, Definition.OutlineData) = (isOutline, isOutline);
        foreach (var field in Definition.PivotFields!.Elements<S.PivotField>())
        {
            field.Compact = isCompact;
            field.Outline = isTabular ? false : null;
        }

        MarkChanged();
    }

    /// <summary>Places subtotals above or below details in the compact and outline layouts.</summary>
    /// <param name="Location">The place.</param>
    public void SubtotalLocation(XlSubtotalLocationType Location)
    {
        foreach (var field in Definition.PivotFields!.Elements<S.PivotField>())
        {
            field.SubtotalTop = Location == XlSubtotalLocationType.xlAtTop ? null : false;
        }

        MarkChanged();
    }

    /// <summary>Shows all items of all fields.</summary>
    public void ClearAllFilters()
    {
        foreach (var field in SourceFields.Where(field => field.Orientation != XlPivotFieldOrientation.xlHidden))
        {
            field.ClearAllFilters();
        }
    }

    /// <summary>Reads new columns and values from the source and makes Excel recalculate the table when the file is opened.</summary>
    public void RefreshTable() => PivotCache.Refresh();

    internal void Delete()
    {
        TableRange2.ClearContents();
        Worksheet.Part.DeletePart(_part);
        Worksheet.Workbook.HasUnusedPivotCaches = true;
        Worksheet.Workbook.Saved = false;
    }

    /// <summary>Updates the layout after a change and tells Excel to calculate the table.</summary>
    internal void MarkChanged()
    {
        Layout.Update();
        PivotCache.MarkChanged();
    }

    internal void AppendField(S.CacheField source)
    {
        var fields = Definition.PivotFields!;
        var field = new S.PivotField { ShowAll = false };
        if (PivotCache.IsCalculated(source))
        {
            (field.DragToRow, field.DragToColumn, field.DragToPage, field.DefaultSubtotal) = (false, false, false, false);
        }

        if (fields.LastChild is S.PivotField sibling)
        {
            (field.Compact, field.Outline, field.SubtotalTop) = (sibling.Compact?.Value, sibling.Outline?.Value, sibling.SubtotalTop?.Value);
        }

        fields.Append(field);
        fields.Count = (uint)fields.ChildElements.Count;
    }

    internal void AddItems(int field, int firstIndex, IReadOnlyList<PivotValue> values) =>
        new PivotSourceField(this, field).AddItems(firstIndex, values);

    internal void RequireFreeFieldName(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (IsNameUsed(name))
        {
            throw new ArgumentException($"The pivot table already has a field named '{name}'.");
        }
    }

    internal void RemoveDataField(S.DataField element)
    {
        var fields = Definition.DataFields!;
        element.Remove();
        if (!fields.Elements<S.DataField>().Any(item => item.Field!.Value == element.Field!.Value))
        {
            ((S.PivotField)Definition.PivotFields!.ChildElements[(int)element.Field!.Value]).DataField = null;
        }

        ForgetReferences(PivotLayout.ValuesField);
        if (!fields.HasChildren)
        {
            fields.Remove();
        }

        UpdateDataFields();
    }

    /// <summary>Removes formats and sorting that depend on a field whose items are no longer there.</summary>
    internal void ForgetReferences(int field)
    {
        var number = unchecked((uint)field);
        var owners = Definition.Descendants<S.PivotAreaReference>()
            .Where(reference => reference.Field?.Value == number)
            .Select(reference => reference.Ancestors().FirstOrDefault(
                item => item is S.Format or S.ConditionalFormat or S.ChartFormat or S.AutoSortScope))
            .OfType<OpenXmlElement>()
            .Distinct()
            .ToList();
        foreach (var owner in owners)
        {
            var parent = owner.Parent!;
            owner.Remove();
            switch (parent)
            {
                case S.PivotField sorted:
                    sorted.SortType = null;
                    break;
                case { HasChildren: false }:
                    parent.Remove();
                    break;
                case S.Formats formats:
                    formats.Count = (uint)formats.ChildElements.Count;
                    break;
                case S.ConditionalFormats formats:
                    formats.Count = (uint)formats.ChildElements.Count;
                    break;
                case S.ChartFormats formats:
                    formats.Count = (uint)formats.ChildElements.Count;
                    break;
            }
        }
    }

    private bool IsNameUsed(string name) => PivotFields.Find(name) is not null;

    private void UpdateDataFields()
    {
        if (Definition.DataFields is { } fields)
        {
            fields.Count = (uint)fields.ChildElements.Count;
        }

        MarkChanged();
    }

    private PivotFields FieldsOn(XlPivotFieldOrientation axis) => new(() => Layout.FieldsOn(axis)
        .Select(index => index == PivotLayout.ValuesField ? DataPivotField : new PivotSourceField(this, index))
        .ToList());

    private void Change(Action change)
    {
        change();
        MarkChanged();
    }

    /// <summary>Excel applies styles without calculating the table.</summary>
    private void ChangeStyle(Action<S.PivotTableStyle> change)
    {
        change(Style);
        Worksheet.Workbook.Saved = false;
    }
}

/// <summary>Fields calculated from other fields.</summary>
public sealed class CalculatedFields : VbaNamedCollection<PivotField>
{
    private readonly PivotTable _table;

    internal CalculatedFields(PivotTable table) => _table = table;

    private protected override IReadOnlyList<PivotField> Items => _table.PivotCache.Fields
        .Select((field, index) => (field, index))
        .Where(item => PivotCache.IsCalculated(item.field))
        .Select(item => (PivotField)new PivotSourceField(_table, item.index))
        .ToList();

    /// <summary>
    /// Adds a field to all pivot tables with the same cache. Use <see cref="PivotTable.AddDataField"/> to show it.
    /// </summary>
    /// <param name="Name">Name of the field.</param>
    /// <param name="Formula">
    /// Formula with names of fields, such as <c>"=Sales-Cost"</c>. Names with spaces or special characters are written in
    /// apostrophes: <c>"='Unit price'*2"</c>.
    /// </param>
    public PivotField Add(string Name, string Formula)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Formula);
        _table.RequireFreeFieldName(Name);
        var cache = _table.PivotCache;
        cache.RequireWorksheetSource();
        cache.AddField(new S.CacheField { Name = Name, NumberFormatId = 0, Formula = Formula.TrimStart('='), DatabaseField = false });
        cache.MarkChanged(isDataChanged: true);
        return this[Name];
    }

    private protected override string NameOf(PivotField item) => item.Name;
}
