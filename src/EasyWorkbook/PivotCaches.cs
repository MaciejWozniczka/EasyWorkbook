using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Pivots;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Sources of pivot tables in a workbook.</summary>
public sealed class PivotCaches : VbaCollection<PivotCache>
{
    private readonly Workbook _workbook;

    internal PivotCaches(Workbook workbook) => _workbook = workbook;

    private protected override IReadOnlyList<PivotCache> Items => Entries
        .Select(entry => new PivotCache(_workbook, (PivotTableCacheDefinitionPart)_workbook.Part.GetPartById(entry.Id!.Value!)))
        .ToList();

    private IEnumerable<S.PivotCache> Entries => _workbook.Document.PivotCaches?.Elements<S.PivotCache>() ?? [];

    /// <summary>Creates a source for pivot tables. Call <see cref="PivotCache.CreatePivotTable"/> next.</summary>
    /// <param name="SourceType">Kind of the source.</param>
    /// <param name="SourceData">
    /// A <see cref="Range"/> with headers in the first row, a <see cref="ListObject"/>, an address such as <c>"Data!A1:D20"</c>
    /// or a name.
    /// </param>
    public PivotCache Create(XlPivotTableSourceType SourceType, object SourceData)
    {
        ArgumentNullException.ThrowIfNull(SourceData);
        if (SourceType != XlPivotTableSourceType.xlDatabase)
        {
            throw new ArgumentOutOfRangeException(nameof(SourceType));
        }

        var source = PivotSource.Describe(_workbook, SourceData);
        var part = _workbook.Part.AddNewPart<PivotTableCacheDefinitionPart>();
        part.PivotCacheDefinition = new S.PivotCacheDefinition(
            new S.CacheSource(source) { Type = S.SourceValues.Worksheet },
            new S.CacheFields { Count = 0 })
        {
            SaveData = false,
            CreatedVersion = PivotCache.Version,
            RefreshedVersion = PivotCache.Version,
            MinRefreshableVersion = 3,
        };
        Register(part);
        _workbook.HasUnusedPivotCaches = true;
        var cache = new PivotCache(_workbook, part);
        cache.Refresh();
        return cache;
    }

    internal void Register(PivotTableCacheDefinitionPart part)
    {
        var id = Entries.Select(entry => entry.CacheId!.Value).DefaultIfEmpty().Max() + 1;
        var caches = _workbook.Document.PivotCaches ??= new S.PivotCaches();
        caches.Append(new S.PivotCache { CacheId = id, Id = _workbook.Part.GetIdOfPart(part) });
    }

    internal uint IdOf(PivotTableCacheDefinitionPart part)
    {
        var relationship = _workbook.Part.GetIdOfPart(part);
        return Entries.First(entry => entry.Id!.Value == relationship).CacheId!.Value;
    }

    /// <summary>Removes caches left after deleted tables.</summary>
    internal void RemoveUnused()
    {
        var used = _workbook.Part.WorksheetParts.SelectMany(sheet => sheet.PivotTableParts).Select(table => table.PivotTableCacheDefinitionPart).ToHashSet();
        foreach (var entry in Entries.ToList())
        {
            var part = (PivotTableCacheDefinitionPart)_workbook.Part.GetPartById(entry.Id!.Value!);
            if (!used.Contains(part))
            {
                entry.Remove();
                _workbook.Part.DeletePart(part);
            }
        }

        if (!Entries.Any())
        {
            _workbook.Document.PivotCaches = null;
        }
    }
}

/// <summary>The source of one or more pivot tables.</summary>
public sealed class PivotCache
{
    /// <summary>Version of Excel 2016 and newer.</summary>
    internal const byte Version = 6;

    private readonly Workbook _workbook;

    internal PivotCache(Workbook workbook, PivotTableCacheDefinitionPart part)
    {
        _workbook = workbook;
        Part = part;
    }

    /// <summary>
    /// Source of the data. It is read as text and can be set to a <see cref="Range"/>, a <see cref="ListObject"/>, an address
    /// or a name. The change applies to every pivot table that uses this cache.
    /// </summary>
    public object SourceData
    {
        get => PivotSource.TextOf(Source);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Source.InsertAfterSelf(PivotSource.Describe(_workbook, value));
            Source.Remove();
            Refresh();
        }
    }

    /// <summary>
    /// Makes Excel fill the tables when the file is opened. It is turned on by every change that needs it, and it stays on in
    /// the file until you turn it off.
    /// </summary>
    public bool RefreshOnFileOpen
    {
        get => Definition.RefreshOnLoad?.Value ?? false;
        set
        {
            Definition.RefreshOnLoad = value ? true : null;
            _workbook.Saved = false;
        }
    }

    internal PivotTableCacheDefinitionPart Part { get; }

    internal IReadOnlyList<S.CacheField> Fields => Definition.CacheFields?.Elements<S.CacheField>().ToList() ?? [];

    /// <summary>Tables that use this cache.</summary>
    internal IEnumerable<PivotTable> Tables => _workbook.Worksheets.SelectMany(sheet => sheet.PivotTables).Where(table => table.PivotCache.Part == Part);

    private S.PivotCacheDefinition Definition => Part.PivotCacheDefinition
        ?? throw new InvalidOperationException("The cache was removed when the workbook was saved, because no pivot table used it.");

    private S.WorksheetSource Source => Definition.CacheSource?.WorksheetSource
        ?? throw new InvalidOperationException("Only pivot tables with a source in the workbook can be changed.");

    /// <summary>Creates a pivot table without fields.</summary>
    /// <param name="TableDestination">
    /// Top left cell of the table: a <see cref="Range"/> or an address with a sheet name. A table with filters needs two
    /// more rows above it, and moves down when there are none.
    /// </param>
    /// <param name="TableName">Name of the table; when omitted, one such as PivotTable1 is given.</param>
    public PivotTable CreatePivotTable(object TableDestination, string? TableName = null)
    {
        var destination = TableDestination switch
        {
            Range range when range.Worksheet.Workbook == _workbook => range,
            string address => Addressing.RangeAddress.FromText(_workbook, address),
            _ => throw new ArgumentException("The destination must be a Range in the same workbook or an address such as \"Report!A3\"."),
        };
        return destination.Worksheet.PivotTables.Add(this, destination, TableName);
    }

    /// <summary>
    /// Reads names of columns and new values from the source and makes Excel recalculate the tables when the file is opened.
    /// </summary>
    public void Refresh()
    {
        var source = PivotSource.Open(_workbook, Source);
        var fields = Fields;
        foreach (var (field, index) in fields.Select((field, index) => (field, index)).Where(item => item.field.DatabaseField?.Value ?? true))
        {
            Update(field, index, source.ValuesOf(field.Name!.Value!));
        }

        // Calculated fields must stay last, so with them new columns are added by Excel.
        if (!fields.Any(IsCalculated))
        {
            foreach (var name in source.Fields.Where(name => !fields.Any(field => name.Equals(field.Name!.Value, StringComparison.OrdinalIgnoreCase))))
            {
                var shared = new S.SharedItems();
                PivotValue.Write(shared, source.ValuesOf(name), isListed: false);
                AddField(new S.CacheField(shared) { Name = name, NumberFormatId = shared.ContainsDate is null ? 0 : NumberFormats.ShortDateId });
            }
        }

        MarkChanged(isDataChanged: true);
    }

    internal static bool IsCalculated(S.CacheField field) => field.Formula is not null;

    /// <summary>Adds a field to the cache and to every table that uses it.</summary>
    internal void AddField(S.CacheField field)
    {
        var fields = Definition.CacheFields ??= new S.CacheFields();
        fields.Append(field);
        fields.Count = (uint)fields.ChildElements.Count;
        foreach (var table in Tables)
        {
            table.AppendField(field);
        }
    }

    /// <summary>Distinct values of a field. Items of pivot tables point at them by position.</summary>
    internal IReadOnlyList<PivotValue> ItemsOf(int index)
    {
        var field = Fields[index];
        if (field.FieldGroup?.GetFirstChild<S.GroupItems>() is { } groups)
        {
            return Read(groups);
        }

        var shared = field.SharedItems ??= new S.SharedItems();
        if (!shared.HasChildren)
        {
            PivotValue.Write(shared, PivotSource.Open(_workbook, Source).ValuesOf(field.Name!.Value!), isListed: true);
            MarkChanged(isDataChanged: true);
        }

        return Read(shared);
    }

    internal bool IsNumeric(int index) =>
        Fields[index] is var field && (IsCalculated(field) || field.SharedItems is { ContainsNumber.Value: true, ContainsString.Value: false });

    internal void RequireWorksheetSource() => _ = Source;

    /// <summary>Tells Excel to calculate the tables. Copies of old data are dropped, because they no longer match.</summary>
    internal void MarkChanged(bool isDataChanged = false)
    {
        RefreshOnFileOpen = true;
        if (isDataChanged && Part.PivotTableCacheRecordsPart is { } records)
        {
            Part.DeletePart(records);
            Definition.Id = null;
            Definition.RecordCount = null;
            Definition.SaveData = false;
        }
    }

    /// <summary>Known values keep their positions, because items of the tables refer to them.</summary>
    private void Update(S.CacheField field, int index, IReadOnlyList<PivotValue> values)
    {
        if (field.FieldGroup is not null)
        {
            return;
        }

        var shared = field.SharedItems ??= new S.SharedItems();
        var known = Read(shared);
        var added = values.Except(known, PivotValue.Comparer).ToList();
        PivotValue.Write(shared, [.. known, .. added], isListed: known.Count > 0);
        if (known.Count > 0 && added.Count > 0)
        {
            foreach (var table in Tables)
            {
                table.AddItems(index, known.Count, added);
            }
        }
    }

    private List<PivotValue> Read(DocumentFormat.OpenXml.OpenXmlElement items) =>
        items.ChildElements.Select(item => PivotValue.Read(_workbook, item)).ToList();
}
