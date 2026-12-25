using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>A worksheet.</summary>
public sealed partial class Worksheet
{
    private S.Worksheet? _frame;
    private SheetData? _data;

    internal Worksheet(Workbook workbook, S.Sheet element, WorksheetPart part, S.Worksheet? frame = null, SheetData? data = null)
    {
        Workbook = workbook;
        Element = element;
        Part = part;
        _frame = frame;
        _data = data;
        Names = new Names(workbook, this);
    }

    /// <summary>The application that holds the workbook.</summary>
    public Application Application => Workbook.Application;

    /// <summary>The workbook this sheet belongs to.</summary>
    public Workbook Parent => Workbook;

    /// <summary>Name on the tab. Renaming updates formulas in the whole workbook.</summary>
    public string Name
    {
        get => Element.Name!.Value!;
        set
        {
            SheetName.Validate(value);
            var oldName = Name;
            if (value == oldName)
            {
                return;
            }

            if (!value.Equals(oldName, StringComparison.OrdinalIgnoreCase) && Workbook.Worksheets.IsUsed(value))
            {
                throw new ArgumentException($"The workbook already has a sheet named '{value}'.");
            }

            WorkbookReferences.RenameSheet(Workbook, oldName, value);
            Element.Name = value;
            Workbook.Saved = false;
        }
    }

    /// <summary>Position among the worksheets, counting from 1.</summary>
    public int Index => Workbook.Worksheets.TakeWhile(sheet => sheet != this).Count() + 1;

    /// <summary>Name of the sheet's module in the macro project, or an empty string.</summary>
    public string CodeName
    {
        get => Frame.SheetProperties?.CodeName?.Value ?? string.Empty;
        internal set => Frame.GetOrAddChild<S.SheetProperties>().CodeName = value;
    }

    /// <summary>Tells whether the sheet is visible.</summary>
    public XlSheetVisibility Visible
    {
        get
        {
            var state = Element.State?.Value ?? S.SheetStateValues.Visible;
            return state == S.SheetStateValues.Hidden ? XlSheetVisibility.xlSheetHidden
                : state == S.SheetStateValues.VeryHidden ? XlSheetVisibility.xlSheetVeryHidden
                : XlSheetVisibility.xlSheetVisible;
        }

        set
        {
            if (value != XlSheetVisibility.xlSheetVisible && Visible == XlSheetVisibility.xlSheetVisible)
            {
                var other = Workbook.Worksheets.FirstOrDefault(sheet => sheet != this && sheet.Visible == XlSheetVisibility.xlSheetVisible)
                    ?? throw new InvalidOperationException("A workbook must contain at least one visible worksheet.");
                if (Workbook.ActiveSheet == this)
                {
                    other.Activate();
                }
            }

            Element.State = value switch
            {
                XlSheetVisibility.xlSheetHidden => S.SheetStateValues.Hidden,
                XlSheetVisibility.xlSheetVeryHidden => S.SheetStateValues.VeryHidden,
                _ => null,
            };
            Workbook.Saved = false;
        }
    }

    /// <summary>The next worksheet, or null for the last one.</summary>
    public Worksheet? Next => Workbook.Worksheets.ElementAtOrDefault(Index);

    /// <summary>The previous worksheet, or null for the first one.</summary>
    public Worksheet? Previous => Workbook.Worksheets.ElementAtOrDefault(Index - 2);

    /// <summary>Returns ranges by address or name, for example <c>Range["A1:C10"]</c>.</summary>
    public RangeSelector Range => new(this);

    /// <summary>All cells; <c>Cells[2, 1]</c> is the cell in row 2 and column 1.</summary>
    public Range Cells => new(this, [CellArea.Sheet]);

    /// <summary>All rows; <c>Rows[2]</c> is the second row and <c>Rows["2:4"]</c> rows 2 to 4.</summary>
    public Range Rows => Cells.Rows;

    /// <summary>All columns; <c>Columns[2]</c> and <c>Columns["B"]</c> are the second column.</summary>
    public Range Columns => Cells.Columns;

    /// <summary>The smallest range that holds all used cells. For an empty sheet, cell A1.</summary>
    public Range UsedRange => new(this, [Data.Bounds() ?? CellArea.Cell(1, 1)]);

    /// <summary>Print settings.</summary>
    public PageSetup PageSetup => new(this);

    /// <summary>Page breaks between rows, set by hand.</summary>
    public HPageBreaks HPageBreaks => new(this);

    /// <summary>Page breaks between columns, set by hand.</summary>
    public VPageBreaks VPageBreaks => new(this);

    /// <summary>The tab of the sheet.</summary>
    public Tab Tab => new(this);

    /// <summary>Links on the sheet.</summary>
    public Hyperlinks Hyperlinks => Cells.Hyperlinks;

    /// <summary>Comments, called notes in newer versions of Excel.</summary>
    public Comments Comments => new(this);

    /// <summary>Pictures, charts and other drawings.</summary>
    public Shapes Shapes => new(this);

    /// <summary>Charts.</summary>
    public ChartObjects ChartObjects => new(this);

    /// <summary>Tables.</summary>
    public ListObjects ListObjects => new(this);

    /// <summary>Pivot tables.</summary>
    public PivotTables PivotTables => new(this);

    /// <summary>Defined names that belong to this sheet.</summary>
    public Names Names { get; }

    internal Workbook Workbook { get; }

    internal S.Sheet Element { get; }

    internal WorksheetPart Part { get; }

    /// <summary>Everything in the sheet except its cells.</summary>
    internal S.Worksheet Frame
    {
        get
        {
            Load();
            return _frame!;
        }
    }

    internal SheetData Data
    {
        get
        {
            Load();
            return _data!;
        }
    }

    internal ColumnStore ColumnStore => new(Frame);

    internal bool IsTabSelected
    {
        set
        {
            foreach (var view in Frame.GetFirstChild<S.SheetViews>()?.Elements<S.SheetView>() ?? [])
            {
                view.TabSelected = value ? true : null;
            }
        }
    }

    /// <summary>Makes this the sheet shown when the file is opened.</summary>
    public void Activate()
    {
        Workbook.Worksheets.Activate(this);
        Workbook.Activate();
    }

    /// <summary>Same as <see cref="Activate"/>.</summary>
    public void Select() => Activate();

    /// <summary>Deletes the sheet. References to it become #REF!.</summary>
    public void Delete() => Workbook.Worksheets.Delete(this);

    /// <summary>Moves the sheet within its workbook.</summary>
    /// <param name="Before">Sheet before which to place this one.</param>
    /// <param name="After">Sheet after which to place this one.</param>
    public void Move(Worksheet? Before = null, Worksheet? After = null)
    {
        if (Before is null && After is null)
        {
            throw new ArgumentException("Give Before or After.");
        }

        Workbook.Worksheets.Place(this, Before, After);
    }

    /// <summary>
    /// Copies the sheet next to another one, which may be in a different workbook of the same application.
    /// Without arguments, copies it to a new workbook. The copy becomes the active sheet.
    /// </summary>
    /// <remarks>In another workbook, a pivot table works only if its source is on the same sheet. Otherwise only its cells are copied.</remarks>
    /// <param name="Before">Sheet before which to place the copy.</param>
    /// <param name="After">Sheet after which to place the copy.</param>
    public void Copy(Worksheet? Before = null, Worksheet? After = null)
    {
        var target = (Before ?? After)?.Workbook ?? Application.Workbooks.CreateEmpty();
        SheetCopier.Copy(this, target, Before, After).Activate();
    }

    /// <summary>Removes page breaks set by hand.</summary>
    public void ResetAllPageBreaks()
    {
        Frame.RemoveAllChildren<S.RowBreaks>();
        Frame.RemoveAllChildren<S.ColumnBreaks>();
        Workbook.Saved = false;
    }

    /// <summary>Pastes the range copied with <see cref="EasyWorkbook.Range.Copy"/>.</summary>
    /// <param name="Destination">Top left cell of the target.</param>
    public void Paste(Range Destination)
    {
        ArgumentNullException.ThrowIfNull(Destination);
        Destination.PasteSpecial();
    }

    /// <summary>The selected cells; A1 when the file does not name any.</summary>
    internal Range Selection => Parse(SelectionElement?.SequenceOfReferences?.InnerText) ?? ActiveCell;

    internal Range ActiveCell => Parse(SelectionElement?.ActiveCell?.Value) ?? Cells[1];

    /// <summary>The first view of the sheet. A file may have none.</summary>
    internal S.SheetView View
    {
        get
        {
            var views = Frame.GetOrAddChild<S.SheetViews>();
            return views.GetFirstChild<S.SheetView>() ?? views.AppendChild(new S.SheetView { WorkbookViewId = 0 });
        }
    }

    private S.Selection? SelectionElement
    {
        get
        {
            // With frozen panes there is one selection for each pane; a missing name means the top left one.
            var view = Frame.GetFirstChild<S.SheetViews>()?.GetFirstChild<S.SheetView>();
            var active = view?.Pane?.ActivePane?.Value ?? S.PaneValues.TopLeft;
            return view?.Elements<S.Selection>().FirstOrDefault(item => (item.Pane?.Value ?? S.PaneValues.TopLeft) == active);
        }
    }

    internal void SetSelection(Range range, Range activeCell)
    {
        _ = View;
        foreach (var view in Frame.GetFirstChild<S.SheetViews>()!.Elements<S.SheetView>())
        {
            view.RemoveAllChildren<S.Selection>();
            view.AddChild(new S.Selection
            {
                Pane = view.Pane?.ActivePane?.Value,
                ActiveCell = A1.CellName(activeCell.Row, activeCell.Column),
                SequenceOfReferences = new ListValue<StringValue>(range.CellAreas.Select(area => new StringValue(area.ToString()))),
            });
        }
    }

    /// <summary>Format of a cell, also of one that is not stored.</summary>
    internal uint StyleAt(int row, int column) =>
        Data.Find(row, column)?.Style ?? Data.FindRow(row)?.Style ?? ColumnStore.StyleOf(column);

    internal Cell CellAt(int row, int column) => Data.GetOrAdd(row, column, ColumnStore.StyleOf);

    /// <summary>Inserts or deletes cells and corrects everything that points at them.</summary>
    internal void Apply(params StructuralEdit[] edits)
    {
        Array.ForEach(edits, Data.Apply);
        WorkbookReferences.Apply(this, edits);
        Workbook.MarkChanged();
    }

    /// <summary>Writes the sheet to its part and tells whether it contains formulas.</summary>
    internal bool Write(SharedStringWriter strings)
    {
        TableHeaders.Synchronize(this);
        var bounds = Data.Bounds();
        Frame.SheetDimension = new S.SheetDimension { Reference = (bounds ?? CellArea.Cell(1, 1)).ToString() };
        SheetXml.Save(Part, Frame, Data, strings);
        return Data.CellsIn(CellArea.Sheet).Any(item => item.Cell.Formula is not null);
    }

    private Range? Parse(string? areas) => AreaList.Parse(areas) is { Count: > 0 } parsed ? new Range(this, [.. parsed]) : null;

    private void Load()
    {
        if (_frame is null)
        {
            try
            {
                (_frame, _data) = SheetXml.Load(Part, Workbook.SharedStrings);
            }
            catch (Exception exception) when (exception is FormatException or OverflowException or ArgumentException or KeyNotFoundException or XmlException)
            {
                throw new InvalidDataException($"The sheet '{Name}' is damaged and cannot be read.", exception);
            }
        }
    }
}
