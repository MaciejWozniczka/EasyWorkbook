using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Tables of a worksheet.</summary>
public sealed partial class ListObjects : VbaNamedCollection<ListObject>
{
    private readonly Worksheet _sheet;

    internal ListObjects(Worksheet sheet) => _sheet = sheet;

    private protected override IReadOnlyList<ListObject> Items =>
        _sheet.Part.TableDefinitionParts.Select(part => new ListObject(_sheet, part)).OrderBy(table => table.Element.Id!.Value).ToList();

    /// <summary>Turns a range into a table.</summary>
    /// <param name="SourceType">Must be <see cref="XlListObjectSourceType.xlSrcRange"/>.</param>
    /// <param name="Source">Cells of the table.</param>
    /// <param name="XlListObjectHasHeaders">Tells whether the first row holds column names. Without them, a row with
    /// names is inserted.</param>
    /// <param name="TableStyleName">Name of the table style.</param>
    public ListObject Add(
        XlListObjectSourceType SourceType,
        Range Source,
        XlYesNoGuess XlListObjectHasHeaders = XlYesNoGuess.xlYes,
        string TableStyleName = "TableStyleMedium2")
    {
        ArgumentNullException.ThrowIfNull(Source);
        if (SourceType != XlListObjectSourceType.xlSrcRange)
        {
            throw new ArgumentException("Only xlSrcRange is supported.", nameof(SourceType));
        }

        if (Source.Worksheet != _sheet || Source.CellAreas.Length > 1)
        {
            throw new ArgumentException("A table must be one block of cells on this worksheet.", nameof(Source));
        }

        var area = Source.FirstArea;
        if (XlListObjectHasHeaders == XlYesNoGuess.xlNo
            || (XlListObjectHasHeaders == XlYesNoGuess.xlGuess && !RowSorter.LooksLikeHeader(_sheet, area)))
        {
            Source.Resize[1].Insert(XlInsertShiftDirection.xlShiftDown);
            area = area with { Bottom = area.Bottom + 1 };
        }

        var isEmpty = area.RowCount == 1;
        area = isEmpty ? area with { Bottom = area.Bottom + 1 } : area;
        RequireFree(area, except: null);
        MergedAreas.Remove(_sheet.Frame, area);

        var tables = Tables.In(_sheet.Workbook.Part.WorksheetParts).ToList();
        var id = Tables.NextId(tables);
        var name = Tables.UniqueName(tables, $"Table{id}");
        var part = _sheet.Part.AddNewPart<TableDefinitionPart>();
        part.Table = new S.Table
        {
            Id = id,
            Name = name,
            DisplayName = name,
            Reference = area.ToString(),
            InsertRow = isEmpty ? true : null,
            TotalsRowShown = false,
            AutoFilter = new S.AutoFilter { Reference = area.ToString() },
            TableColumns = new S.TableColumns(Enumerable.Range(1, area.ColumnCount)
                .Select(number => new S.TableColumn { Id = (uint)number, Name = $"Column{number}" })) { Count = (uint)area.ColumnCount },
            TableStyleInfo = new S.TableStyleInfo
            {
                Name = TableStyleName, ShowFirstColumn = false, ShowLastColumn = false, ShowRowStripes = true, ShowColumnStripes = false,
            },
        };
        var list = _sheet.Frame.GetOrAddChild<S.TableParts>();
        list.Append(new S.TablePart { Id = _sheet.Part.GetIdOfPart(part) });
        list.Count = (uint)list.ChildElements.Count;
        TableHeaders.Synchronize(_sheet);
        _sheet.Workbook.MarkChanged();
        return new ListObject(_sheet, part);
    }

    /// <summary>Finds cells by table name, for example <c>Orders</c>, <c>Orders[Price]</c> or <c>Orders[#Headers]</c>.</summary>
    internal static Range? FindRange(Workbook workbook, string text)
    {
        var match = TableAddress().Match(text);
        if (!match.Success
            || workbook.Worksheets.Select(sheet => sheet.ListObjects.Find(match.Groups["table"].Value)).FirstOrDefault(item => item is not null) is not { } table)
        {
            return null;
        }

        return match.Groups["column"].Value switch
        {
            "" or "#Data" => table.DataBodyRange,
            "#All" => table.Range,
            "#Headers" => table.HeaderRowRange,
            "#Totals" => table.TotalsRowRange,
            var column => table.ListColumns[TableReferences.UnescapeColumn(column)].DataBodyRange,
        };
    }

    internal ListObject? At(int row, int column) => this.FirstOrDefault(table => table.Area.Contains(row, column));

    internal void RequireFree(CellArea area, ListObject? except)
    {
        if (this.FirstOrDefault(table => table.Element != except?.Element && table.Area.Intersect(area) is not null) is { } other)
        {
            throw new InvalidOperationException($"The range overlaps the table '{other.Name}'.");
        }
    }

    private protected override string NameOf(ListObject item) => item.Name;

    [GeneratedRegex(@"^(?<table>[\p{L}_\\][\p{L}\p{N}_.\\]*)(?:\[(?<column>(?:[^\[\]']|'.)*)\])?$")]
    private static partial Regex TableAddress();
}

/// <summary>A table.</summary>
public sealed partial class ListObject
{
    private readonly Worksheet _sheet;
    private readonly TableDefinitionPart _part;

    internal ListObject(Worksheet sheet, TableDefinitionPart part)
    {
        _sheet = sheet;
        _part = part;
    }

    /// <summary>The worksheet with the table.</summary>
    public Worksheet Parent => _sheet;

    /// <summary>Name used in formulas. Renaming updates them.</summary>
    public string Name
    {
        get => Element.DisplayName!.Value!;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (!ValidName().IsMatch(value) || A1.TryParse(value, out _))
            {
                throw new ArgumentException($"'{value}' is not a valid table name.");
            }

            var oldName = Name;
            var isTaken = Tables.In(_sheet.Workbook.Part.WorksheetParts)
                .Any(table => table != Element && value.Equals(table.DisplayName!.Value, StringComparison.OrdinalIgnoreCase));
            if (isTaken || _sheet.Workbook.Names.Find(value) is not null)
            {
                throw new ArgumentException($"The name '{value}' is already used.");
            }

            WorkbookReferences.RewriteFormulas(_sheet.Workbook, (formula, _) => TableReferences.RenameTable(formula, oldName, value));
            Element.Name = value;
            Element.DisplayName = value;
            _sheet.Workbook.MarkChanged();
        }
    }

    /// <summary>All cells of the table.</summary>
    public Range Range => new(_sheet, [Area]);

    /// <summary>The row with column names, or null when it is hidden.</summary>
    public Range? HeaderRowRange => HasHeaders ? new Range(_sheet, [Area with { Bottom = Area.Top }]) : null;

    /// <summary>The data, or null when the table is empty.</summary>
    public Range? DataBodyRange => IsEmpty ? null : new Range(_sheet, [DataArea]);

    /// <summary>The totals row, or null when it is not shown.</summary>
    public Range? TotalsRowRange => ShowTotals ? new Range(_sheet, [Area with { Top = Area.Bottom }]) : null;

    /// <summary>Columns.</summary>
    public ListColumns ListColumns => new(this);

    /// <summary>Rows of data.</summary>
    public ListRows ListRows => new(this);

    /// <summary>Name of the table style, such as <c>TableStyleLight9</c>. An empty string removes the style.</summary>
    public string TableStyle
    {
        get => Element.TableStyleInfo?.Name?.Value ?? string.Empty;
        set => ChangeStyle(style => style.Name = string.IsNullOrEmpty(value) ? null : value);
    }

    /// <summary>Shades every other row.</summary>
    public bool ShowTableStyleRowStripes
    {
        get => Element.TableStyleInfo?.ShowRowStripes?.Value ?? false;
        set => ChangeStyle(style => style.ShowRowStripes = value);
    }

    /// <summary>Shades every other column.</summary>
    public bool ShowTableStyleColumnStripes
    {
        get => Element.TableStyleInfo?.ShowColumnStripes?.Value ?? false;
        set => ChangeStyle(style => style.ShowColumnStripes = value);
    }

    /// <summary>Highlights the first column.</summary>
    public bool ShowTableStyleFirstColumn
    {
        get => Element.TableStyleInfo?.ShowFirstColumn?.Value ?? false;
        set => ChangeStyle(style => style.ShowFirstColumn = value);
    }

    /// <summary>Highlights the last column.</summary>
    public bool ShowTableStyleLastColumn
    {
        get => Element.TableStyleInfo?.ShowLastColumn?.Value ?? false;
        set => ChangeStyle(style => style.ShowLastColumn = value);
    }

    /// <summary>Shows filter buttons in the header.</summary>
    public bool ShowAutoFilter
    {
        get => Element.AutoFilter is not null;
        set
        {
            if (value == ShowAutoFilter)
            {
                return;
            }

            AutoFilter?.ShowAllData();
            Element.AutoFilter = value ? new S.AutoFilter() : null;
            Tables.SetArea(Element, Area);
            _sheet.Workbook.Saved = false;
        }
    }

    /// <summary>The filter of the table, or null without filter buttons.</summary>
    public AutoFilter? AutoFilter => Element.AutoFilter is { } filter ? new AutoFilter(_sheet, filter) : null;

    /// <summary>
    /// Shows a row with totals under the data. As in Excel, the first column gets the label "Total" and the last one
    /// a sum or a count.
    /// </summary>
    public bool ShowTotals
    {
        get => (Element.TotalsRowCount?.Value ?? 0) > 0;
        set
        {
            if (value == ShowTotals)
            {
                return;
            }

            var area = Area;
            if (value)
            {
                AddRowAt(area.Bottom + 1);
                Element.TotalsRowCount = 1;
                Element.TotalsRowShown = null;
                Tables.SetArea(Element, area with { Bottom = area.Bottom + 1 });
                WriteDefaultTotals();
            }
            else
            {
                TotalsRowRange!.Clear();
                Element.TotalsRowCount = null;
                Element.TotalsRowShown = false;
                foreach (var column in Element.TableColumns!.Elements<S.TableColumn>())
                {
                    (column.TotalsRowFunction, column.TotalsRowLabel, column.TotalsRowFormula) = (null, null, null);
                }

                Tables.SetArea(Element, area with { Bottom = area.Bottom - 1 });
            }

            _sheet.Workbook.MarkChanged();
        }
    }

    internal S.Table Element => _part.Table!;

    internal Worksheet Worksheet => _sheet;

    internal CellArea Area => Tables.AreaOf(Element);

    internal bool HasHeaders => (Element.HeaderRowCount?.Value ?? 1) > 0;

    /// <summary>True for a table with only a blank row, which waits for data.</summary>
    internal bool IsEmpty => Element.InsertRow?.Value == true && !_sheet.Data.HasContent(DataArea);

    internal CellArea DataArea => Area with
    {
        Top = Area.Top + (HasHeaders ? 1 : 0),
        Bottom = Area.Bottom - (ShowTotals ? 1 : 0),
    };

    /// <summary>Changes the cells of the table. The header must stay in the same row.</summary>
    /// <param name="Range">New cells, with the header.</param>
    public void Resize(Range Range)
    {
        ArgumentNullException.ThrowIfNull(Range);
        var (before, after) = (Area, Range.FirstArea);
        if (Range.Worksheet != _sheet || Range.CellAreas.Length > 1 || after.Top != before.Top || after.Intersect(before) is null)
        {
            throw new ArgumentException("The new range must overlap the table and start in the same row.", nameof(Range));
        }

        if (ShowTotals)
        {
            throw new InvalidOperationException("Hide the totals row before resizing the table.");
        }

        if (after.RowCount < (HasHeaders ? 2 : 1))
        {
            throw new ArgumentException("A table must have at least one row of data.", nameof(Range));
        }

        ChangeArea(after);
    }

    /// <summary>Turns the table into plain cells. The look of the table style is lost, and formulas get plain references.</summary>
    /// <exception cref="InvalidOperationException">Formulas use the table; they would stop working.</exception>
    public void Unlist()
    {
        if (IsUsedInFormulas())
        {
            throw new InvalidOperationException($"Formulas refer to the table '{Name}'. Change them to plain references first.");
        }

        AutoFilter?.ShowAllData();
        Tables.Delete(_sheet, _part);
        _sheet.Workbook.MarkChanged();
    }

    /// <summary>Deletes the table with its cells. Cells below move up.</summary>
    public void Delete() => Range.Delete(XlDeleteShiftDirection.xlShiftUp);

    /// <summary>Makes room for a row of the table; cells below the table move down only when there are any.</summary>
    internal void AddRowAt(int row)
    {
        var line = Area with { Top = row, Bottom = row };
        if (row <= Area.Bottom || _sheet.Data.HasContent(line with { Bottom = CellArea.MaxRow }))
        {
            new Range(_sheet, [line]).Insert(XlInsertShiftDirection.xlShiftDown);
        }
    }

    /// <summary>Changes the area. Columns keep their names as long as they stay in the table; new ones get names.</summary>
    internal void ChangeArea(CellArea after)
    {
        var before = Area;
        _sheet.ListObjects.RequireFree(after, except: this);
        MergedAreas.Remove(_sheet.Frame, after);
        var columns = Element.TableColumns!;
        var kept = columns.Elements<S.TableColumn>().ToList();
        var nextId = kept.Max(item => item.Id!.Value) + 1;
        var items = Enumerable.Range(after.Left, after.ColumnCount).Select(column => column >= before.Left && column <= before.Right
            ? kept[column - before.Left]
            : new S.TableColumn { Id = nextId, Name = $"Column{nextId++}" }).ToList();
        columns.RemoveAllChildren();
        columns.Append(items);
        columns.Count = (uint)items.Count;
        Tables.SetArea(Element, after);
        TableHeaders.Synchronize(_sheet);
        _sheet.Workbook.MarkChanged();
    }

    private void WriteDefaultTotals()
    {
        var columns = ListColumns;
        columns[1].SetTotalsLabel("Total");
        if (columns.Count > 1)
        {
            var last = columns[columns.Count];
            var isNumeric = last.DataBodyRange is { } data
                && _sheet.Data.CellsIn(data.FirstArea).All(item => item.Cell.IsEmpty || item.Cell.Formula is not null || item.Cell.Value is double);
            last.TotalsCalculation = isNumeric ? XlTotalsCalculation.xlTotalsCalculationSum : XlTotalsCalculation.xlTotalsCalculationCount;
        }
    }

    private bool IsUsedInFormulas()
    {
        var isUsed = false;
        var placeholder = Name + "_";
        WorkbookReferences.RewriteFormulas(_sheet.Workbook, (formula, _) =>
        {
            isUsed |= TableReferences.RenameTable(formula, Name, placeholder) != formula;
            return formula;
        });
        return isUsed;
    }

    private void ChangeStyle(Action<S.TableStyleInfo> change)
    {
        change(Element.TableStyleInfo ??= new S.TableStyleInfo { ShowRowStripes = true });
        _sheet.Workbook.Saved = false;
    }

    [GeneratedRegex(@"^[\p{L}_\\][\p{L}\p{N}_.\\]{0,254}$")]
    private static partial Regex ValidName();
}

/// <summary>Columns of a table.</summary>
public sealed class ListColumns : VbaNamedCollection<ListColumn>
{
    private readonly ListObject _table;

    internal ListColumns(ListObject table) => _table = table;

    private protected override IReadOnlyList<ListColumn> Items =>
        _table.Element.TableColumns!.Elements<S.TableColumn>().Select((element, index) => new ListColumn(_table, element, index + 1)).ToList();

    /// <summary>Adds a column. Cells to the right of the table move only when the column is added inside of it.</summary>
    /// <param name="Position">Position from 1. When omitted, the column is added at the end.</param>
    public ListColumn Add(int? Position = null)
    {
        var position = Position ?? Count + 1;
        if (position < 1 || position > Count + 1)
        {
            throw new ArgumentOutOfRangeException(nameof(Position));
        }

        var (area, sheet) = (_table.Area, _table.Worksheet);
        var isInside = position > 1 && position <= Count;
        var added = area with { Left = area.Left + position - 1, Right = area.Left + position - 1 };
        if (position <= Count || sheet.Data.HasContent(added with { Right = CellArea.MaxColumn }))
        {
            new Range(sheet, [added]).Insert(XlInsertShiftDirection.xlShiftToRight);
        }

        if (!isInside)
        {
            // The table itself does not grow when cells are inserted next to it.
            _table.ChangeArea(area with { Right = area.Right + 1 });
        }

        return this[position];
    }

    private protected override string NameOf(ListColumn item) => item.Name;
}

/// <summary>A column of a table.</summary>
public sealed class ListColumn
{
    private static readonly EnumMap<XlTotalsCalculation, S.TotalsRowFunctionValues> Functions = new(
        (XlTotalsCalculation.xlTotalsCalculationNone, S.TotalsRowFunctionValues.None),
        (XlTotalsCalculation.xlTotalsCalculationSum, S.TotalsRowFunctionValues.Sum),
        (XlTotalsCalculation.xlTotalsCalculationAverage, S.TotalsRowFunctionValues.Average),
        (XlTotalsCalculation.xlTotalsCalculationCount, S.TotalsRowFunctionValues.Count),
        (XlTotalsCalculation.xlTotalsCalculationCountNums, S.TotalsRowFunctionValues.CountNumbers),
        (XlTotalsCalculation.xlTotalsCalculationMin, S.TotalsRowFunctionValues.Minimum),
        (XlTotalsCalculation.xlTotalsCalculationMax, S.TotalsRowFunctionValues.Maximum),
        (XlTotalsCalculation.xlTotalsCalculationStdDev, S.TotalsRowFunctionValues.StandardDeviation),
        (XlTotalsCalculation.xlTotalsCalculationVar, S.TotalsRowFunctionValues.Variance),
        (XlTotalsCalculation.xlTotalsCalculationCustom, S.TotalsRowFunctionValues.Custom));

    /// <summary>First arguments of SUBTOTAL that skip hidden rows, as used by Excel.</summary>
    private static readonly Dictionary<XlTotalsCalculation, int> SubtotalCodes = new()
    {
        [XlTotalsCalculation.xlTotalsCalculationAverage] = 101,
        [XlTotalsCalculation.xlTotalsCalculationCountNums] = 102,
        [XlTotalsCalculation.xlTotalsCalculationCount] = 103,
        [XlTotalsCalculation.xlTotalsCalculationMax] = 104,
        [XlTotalsCalculation.xlTotalsCalculationMin] = 105,
        [XlTotalsCalculation.xlTotalsCalculationStdDev] = 107,
        [XlTotalsCalculation.xlTotalsCalculationSum] = 109,
        [XlTotalsCalculation.xlTotalsCalculationVar] = 110,
    };

    private readonly ListObject _table;
    private readonly S.TableColumn _element;

    internal ListColumn(ListObject table, S.TableColumn element, int index)
    {
        _table = table;
        _element = element;
        Index = index;
    }

    /// <summary>Position in the table, counting from 1.</summary>
    public int Index { get; }

    /// <summary>Name in the header. Renaming updates formulas.</summary>
    public string Name
    {
        get => TableHeaders.NameOf(_element);
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            if (_table.ListColumns.Find(value) is { } other && other.Index != Index)
            {
                throw new ArgumentException($"The table already has a column named '{value}'.");
            }

            TableHeaders.Rename(_table.Worksheet, _table.Element, _element, value);
            if (_table.HasHeaders)
            {
                Range.Cells[1].Value = "'" + value;
            }
        }
    }

    /// <summary>All cells of the column.</summary>
    public Range Range => Part(_table.Area);

    /// <summary>The data, or null when the table is empty.</summary>
    public Range? DataBodyRange => _table.IsEmpty ? null : Part(_table.DataArea);

    /// <summary>The cell in the totals row, or null when it is not shown.</summary>
    public Range? Total => _table.TotalsRowRange is { } totals ? Part(totals.FirstArea) : null;

    /// <summary>Calculation in the totals row.</summary>
    public XlTotalsCalculation TotalsCalculation
    {
        get => Functions.Read(_element.TotalsRowFunction?.Value);
        set
        {
            if (value != XlTotalsCalculation.xlTotalsCalculationNone && !SubtotalCodes.ContainsKey(value))
            {
                throw new ArgumentException("Assign custom totals as a formula of the Total cell.");
            }

            _table.ShowTotals = true;
            _element.TotalsRowLabel = null;
            _element.TotalsRowFormula = null;
            _element.TotalsRowFunction = Functions[value];
            Total!.Formula = SubtotalCodes.TryGetValue(value, out var code)
                ? $"=SUBTOTAL({code},{_table.Name}[{TableReferences.EscapeColumn(Name)}])"
                : null;
        }
    }

    /// <summary>Deletes the column. Cells to the right of the table move left.</summary>
    public void Delete() => Range.Delete(XlDeleteShiftDirection.xlShiftToLeft);

    internal void SetTotalsLabel(string label)
    {
        _element.TotalsRowLabel = label;
        Total!.Value = label;
    }

    private Range Part(CellArea area) =>
        new(_table.Worksheet, [area with { Left = area.Left + Index - 1, Right = area.Left + Index - 1 }]);
}

/// <summary>Rows of data in a table.</summary>
public sealed class ListRows : VbaCollection<ListRow>
{
    private readonly ListObject _table;

    internal ListRows(ListObject table) => _table = table;

    private protected override IReadOnlyList<ListRow> Items => _table.IsEmpty
        ? []
        : Enumerable.Range(1, _table.DataArea.RowCount).Select(index => new ListRow(_table, index)).ToList();

    /// <summary>
    /// Adds a row and returns it. Formats and formulas come from the neighbouring row. Cells under the table move down
    /// when there are any.
    /// </summary>
    /// <param name="Position">Position from 1. When omitted, the row is added at the end.</param>
    public ListRow Add(int? Position = null)
    {
        var sheet = _table.Worksheet;
        if (_table.IsEmpty)
        {
            _table.Element.InsertRow = null;
            return new ListRow(_table, 1);
        }

        var (area, data) = (_table.Area, _table.DataArea);
        var position = Position ?? data.RowCount + 1;
        if (position < 1 || position > data.RowCount + 1)
        {
            throw new ArgumentOutOfRangeException(nameof(Position));
        }

        var row = data.Top + position - 1;
        _table.AddRowAt(row);
        Tables.SetArea(_table.Element, area with { Bottom = area.Bottom + 1 });
        var template = position > 1 ? row - 1 : row + 1;
        foreach (var (_, column, source) in sheet.Data.CellsIn(area with { Top = template, Bottom = template }).ToList())
        {
            var cell = sheet.CellAt(row, column);
            cell.Style = source.Style;
            if (source.Formula is { RawXml: null, ArrayReference: null } formula)
            {
                cell.SetContent(null, new CellFormula(FormulaText.Shift(formula.Text, row - template, 0)));
            }
        }

        sheet.Workbook.MarkChanged();
        return new ListRow(_table, position);
    }
}

/// <summary>A row of data in a table.</summary>
public sealed class ListRow
{
    private readonly ListObject _table;

    internal ListRow(ListObject table, int index)
    {
        _table = table;
        Index = index;
    }

    /// <summary>Position among the rows of data, counting from 1.</summary>
    public int Index { get; }

    /// <summary>Cells of the row.</summary>
    public Range Range
    {
        get
        {
            var row = _table.DataArea.Top + Index - 1;
            return new Range(_table.Worksheet, [_table.Area with { Top = row, Bottom = row }]);
        }
    }

    /// <summary>Deletes the row. Cells below move up.</summary>
    public void Delete()
    {
        if (_table.DataArea.RowCount > 1)
        {
            Range.Delete(XlDeleteShiftDirection.xlShiftUp);
            return;
        }

        // A table always has at least one row, so the last one is only emptied.
        Range.ClearContents();
        _table.Element.InsertRow = true;
    }
}
