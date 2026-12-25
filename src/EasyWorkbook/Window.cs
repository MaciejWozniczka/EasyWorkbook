using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>View settings of the active worksheet, as <c>ActiveWindow</c> in VBA.</summary>
public sealed class Window
{
    private readonly Workbook _workbook;

    internal Window(Workbook workbook) => _workbook = workbook;

    /// <summary>The worksheet whose view is changed.</summary>
    public Worksheet ActiveSheet => _workbook.ActiveSheet;

    /// <summary>The active cell of the worksheet.</summary>
    public Range ActiveCell => ActiveSheet.ActiveCell;

    /// <summary>The selected cells of the worksheet.</summary>
    public Range Selection => ActiveSheet.Selection;

    /// <summary>Zoom in percent, from 10 to 400.</summary>
    public int Zoom
    {
        get => (int)(View.ZoomScale?.Value ?? 100);
        set
        {
            if (value is < 10 or > 400)
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Zoom must be from 10 to 400.");
            }

            View.ZoomScale = (uint)value;
            View.ZoomScaleNormal = (uint)value;
        }
    }

    /// <summary>Shows gridlines.</summary>
    public bool DisplayGridlines
    {
        get => View.ShowGridLines?.Value ?? true;
        set => View.ShowGridLines = value ? null : false;
    }

    /// <summary>Shows row and column headings.</summary>
    public bool DisplayHeadings
    {
        get => View.ShowRowColHeaders?.Value ?? true;
        set => View.ShowRowColHeaders = value ? null : false;
    }

    /// <summary>Shows zero values.</summary>
    public bool DisplayZeros
    {
        get => View.ShowZeros?.Value ?? true;
        set => View.ShowZeros = value ? null : false;
    }

    /// <summary>Number of rows above the split.</summary>
    public int SplitRow
    {
        get => (int)(View.Pane?.VerticalSplit?.Value ?? 0);
        set => Freeze(value, SplitColumn);
    }

    /// <summary>Number of columns to the left of the split.</summary>
    public int SplitColumn
    {
        get => (int)(View.Pane?.HorizontalSplit?.Value ?? 0);
        set => Freeze(SplitRow, value);
    }

    /// <summary>
    /// Freezes the rows and columns set by <see cref="SplitRow"/> and <see cref="SplitColumn"/>, or those above and to
    /// the left of the selected cell when no split is set. A split set by this library is always frozen.
    /// </summary>
    public bool FreezePanes
    {
        get => View.Pane?.State?.Value is { } state && (state == S.PaneStateValues.Frozen || state == S.PaneStateValues.FrozenSplit);
        set
        {
            if (!value)
            {
                Freeze(0, 0);
            }
            else if (View.Pane is null && View.GetFirstChild<S.Selection>()?.ActiveCell?.Value is { } cell)
            {
                var area = A1.Parse(cell);
                Freeze(area.Top - 1, area.Left - 1);
            }
        }
    }

    private S.SheetView View
    {
        get
        {
            _workbook.Saved = false;
            var views = ActiveSheet.Frame.GetOrAddChild<S.SheetViews>();
            return views.GetFirstChild<S.SheetView>() ?? views.AppendChild(new S.SheetView { WorkbookViewId = 0 });
        }
    }

    private void Freeze(int rows, int columns)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);
        var view = View;
        view.RemoveAllChildren<S.Selection>();
        view.Pane = null;
        if (rows == 0 && columns == 0)
        {
            return;
        }

        var pane = rows == 0 ? S.PaneValues.TopRight : columns == 0 ? S.PaneValues.BottomLeft : S.PaneValues.BottomRight;
        view.AddChild(new S.Pane
        {
            VerticalSplit = rows == 0 ? null : rows,
            HorizontalSplit = columns == 0 ? null : columns,
            TopLeftCell = A1.CellName(rows + 1, columns + 1),
            ActivePane = pane,
            State = S.PaneStateValues.Frozen,
        });
        view.AddChild(new S.Selection { Pane = pane });
    }
}
