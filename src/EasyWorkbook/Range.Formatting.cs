using EasyWorkbook.Addressing;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

public sealed partial class Range
{
    private static readonly EnumMap<XlHAlign, S.HorizontalAlignmentValues> HorizontalAlignments = new(
        (XlHAlign.xlHAlignGeneral, S.HorizontalAlignmentValues.General),
        (XlHAlign.xlHAlignLeft, S.HorizontalAlignmentValues.Left),
        (XlHAlign.xlHAlignCenter, S.HorizontalAlignmentValues.Center),
        (XlHAlign.xlHAlignRight, S.HorizontalAlignmentValues.Right),
        (XlHAlign.xlHAlignFill, S.HorizontalAlignmentValues.Fill),
        (XlHAlign.xlHAlignJustify, S.HorizontalAlignmentValues.Justify),
        (XlHAlign.xlHAlignCenterAcrossSelection, S.HorizontalAlignmentValues.CenterContinuous),
        (XlHAlign.xlHAlignDistributed, S.HorizontalAlignmentValues.Distributed));

    private static readonly EnumMap<XlVAlign, S.VerticalAlignmentValues> VerticalAlignments = new(
        (XlVAlign.xlVAlignBottom, S.VerticalAlignmentValues.Bottom),
        (XlVAlign.xlVAlignTop, S.VerticalAlignmentValues.Top),
        (XlVAlign.xlVAlignCenter, S.VerticalAlignmentValues.Center),
        (XlVAlign.xlVAlignJustify, S.VerticalAlignmentValues.Justify),
        (XlVAlign.xlVAlignDistributed, S.VerticalAlignmentValues.Distributed));

    /// <summary>Font of the cells.</summary>
    public Font Font => new(new FormatPart<S.Font>(
        Styles.Theme,
        () => StylesInUse().Select(Styles.FontOf).ToHashSet(),
        change =>
        {
            ChangeFormat(style => Styles.WithFont(style, change));
            ChangeCharacters(change);
        }));

    /// <summary>Fill of the cells.</summary>
    public Interior Interior => new(new FormatPart<S.Fill>(
        Styles.Theme,
        () => StylesInUse().Select(Styles.FillOf).ToHashSet(),
        change => ChangeFormat(style => Styles.WithFill(style, change))));

    /// <summary>Borders of the cells.</summary>
    public Borders Borders => new(FindBorder);

    /// <summary>Conditional formats.</summary>
    public FormatConditions FormatConditions => new(this);

    /// <summary>Number format with English codes, for example <c>#,##0.00</c>. Null when cells differ.</summary>
    public string? NumberFormat
    {
        get => Common(Styles.NumberFormat);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            ChangeFormat(style => Styles.WithNumberFormat(style, value.Length == 0 ? NumberFormats.General : value));
        }
    }

    /// <summary>Horizontal alignment. Null when cells differ.</summary>
    public XlHAlign? HorizontalAlignment
    {
        get => Common(style => (XlHAlign?)HorizontalAlignments.Read(Styles[style].Alignment?.Horizontal?.Value));
        set => ChangeAlignment(alignment => alignment.Horizontal = HorizontalAlignments[value ?? XlHAlign.xlHAlignGeneral]);
    }

    /// <summary>Vertical alignment. Null when cells differ.</summary>
    public XlVAlign? VerticalAlignment
    {
        get => Common(style => (XlVAlign?)VerticalAlignments.Read(Styles[style].Alignment?.Vertical?.Value));
        set => ChangeAlignment(alignment => alignment.Vertical = VerticalAlignments[value ?? XlVAlign.xlVAlignBottom]);
    }

    /// <summary>Wraps long text into lines. Null when cells differ.</summary>
    public bool? WrapText
    {
        get => Common(style => (bool?)(Styles[style].Alignment?.WrapText?.Value ?? false));
        set => ChangeAlignment(alignment => alignment.WrapText = value == true ? true : null);
    }

    /// <summary>Makes text smaller so that it fits the column. Null when cells differ.</summary>
    public bool? ShrinkToFit
    {
        get => Common(style => (bool?)(Styles[style].Alignment?.ShrinkToFit?.Value ?? false));
        set => ChangeAlignment(alignment => alignment.ShrinkToFit = value == true ? true : null);
    }

    /// <summary>Indent from 0 to 250. Null when cells differ.</summary>
    public int? IndentLevel
    {
        get => Common(style => (int?)(Styles[style].Alignment?.Indent?.Value ?? 0));
        set
        {
            if (value is not (>= 0 and <= 250))
            {
                throw new ArgumentOutOfRangeException(nameof(value), "IndentLevel must be from 0 to 250.");
            }

            ChangeAlignment(alignment =>
            {
                alignment.Indent = value == 0 ? null : (uint)value;
                if (value > 0 && (alignment.Horizontal is null || alignment.Horizontal.Value == S.HorizontalAlignmentValues.General))
                {
                    alignment.Horizontal = S.HorizontalAlignmentValues.Left;
                }
            });
        }
    }

    /// <summary>Text angle from -90 to 90 degrees. Null when cells differ.</summary>
    public int? Orientation
    {
        get => Common(style => (int?)ToAngle(Styles[style].Alignment?.TextRotation?.Value ?? 0));
        set
        {
            if (value is not (>= -90 and <= 90))
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Orientation must be from -90 to 90.");
            }

            // Files store angles below zero as 91 to 180.
            ChangeAlignment(alignment => alignment.TextRotation = (uint)(value < 0 ? 90 - value : value));
        }
    }

    /// <summary>Prevents changes when the sheet is protected. Cells are locked by default. Null when cells differ.</summary>
    public bool? Locked
    {
        get => Common(style => (bool?)(Styles[style].Protection?.Locked?.Value ?? true));
        set => ChangeFormat(style => Styles.WithProtection(style, protection => protection.Locked = value));
    }

    /// <summary>Hides formulas when the sheet is protected. Null when cells differ.</summary>
    public bool? FormulaHidden
    {
        get => Common(style => (bool?)(Styles[style].Protection?.Hidden?.Value ?? false));
        set => ChangeFormat(style => Styles.WithProtection(style, protection => protection.Hidden = value));
    }

    /// <summary>Name of the cell style, for example <c>Good</c>. Assigning one replaces the whole format. Null when cells differ.</summary>
    public string? Style
    {
        get => Common(style => Worksheet.Workbook.Styles.NameOf(Styles[style].FormatId?.Value ?? 0));
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            var format = Worksheet.Workbook.Styles[value].ToCellFormat();
            var index = Styles.Intern(format);
            ChangeFormat(_ => index);
        }
    }

    /// <summary>True when the range is one merged area or part of it, false when nothing is merged, and null otherwise.</summary>
    /// <remarks>Setting the property merges or splits the cells.</remarks>
    public bool? MergeCells
    {
        get
        {
            var merged = MergedAreas.In(Worksheet.Frame).Where(area => area.Intersect(FirstArea) is not null).ToList();
            return merged.Count == 0 ? false : merged.Exists(area => area.Contains(FirstArea)) ? true : null;
        }

        set
        {
            if (value == true)
            {
                Merge();
            }
            else
            {
                UnMerge();
            }
        }
    }

    /// <summary>The merged area that contains the first cell, or the cell itself.</summary>
    public Range MergeArea => new(Worksheet,
        [MergedAreas.In(Worksheet.Frame).Where(area => area.Contains(Row, Column)).DefaultIfEmpty(CellArea.Cell(Row, Column)).First()]);

    private StyleRegistry Styles => Worksheet.Workbook.StyleRegistry;

    /// <summary>Merges the cells. Only the value of the first cell is kept.</summary>
    /// <param name="Across">When true, merges each row separately.</param>
    public void Merge(bool Across = false)
    {
        foreach (var area in CellAreas)
        {
            if (Across && area.RowCount > 1)
            {
                foreach (var row in new Range(Worksheet, [area]).Rows)
                {
                    row.Merge();
                }

                continue;
            }

            MergedAreas.Remove(Worksheet.Frame, area);
            if (area.CellCount == 1)
            {
                continue;
            }

            foreach (var (row, column, cell) in Worksheet.Data.CellsIn(area).ToList())
            {
                if ((row, column) != (area.Top, area.Left))
                {
                    cell.SetContent(null, null);
                }
            }

            MergedAreas.Add(Worksheet.Frame, area);
        }

        Worksheet.Workbook.MarkChanged();
    }

    /// <summary>Splits all merged areas that touch the range.</summary>
    public void UnMerge()
    {
        foreach (var area in CellAreas)
        {
            MergedAreas.Remove(Worksheet.Frame, area);
        }

        Worksheet.Workbook.Saved = false;
    }

    /// <summary>Draws a border around the range.</summary>
    /// <param name="LineStyle">Line style.</param>
    /// <param name="Weight">Thickness.</param>
    /// <param name="Color">Color; automatic when omitted.</param>
    public void BorderAround(
        XlLineStyle LineStyle = XlLineStyle.xlContinuous,
        XlBorderWeight Weight = XlBorderWeight.xlThin,
        System.Drawing.Color? Color = null)
    {
        foreach (var side in new[] { XlBordersIndex.xlEdgeLeft, XlBordersIndex.xlEdgeTop, XlBordersIndex.xlEdgeBottom, XlBordersIndex.xlEdgeRight })
        {
            var border = Borders[side];
            border.LineStyle = LineStyle;
            border.Weight = Weight;
            if (Color is not null)
            {
                border.Color = Color;
            }
        }
    }

    /// <summary>Applies a change to the format of every cell, and of whole rows and columns.</summary>
    internal void ChangeFormat(Func<uint, uint> change)
    {
        var results = new Dictionary<uint, uint>();
        var data = Worksheet.Data;
        foreach (var area in CellAreas)
        {
            if (area.IsEntireColumns)
            {
                Worksheet.ColumnStore.Update(area.Left, area.Right, column => column.Style = Changed(column.Style?.Value ?? 0));
                foreach (var (row, rowData) in data.RowsIn(area.Top, area.Bottom).Where(item => item.Value.Style is not null).ToList())
                {
                    if (area.IsEntireRows)
                    {
                        rowData.Style = Changed(rowData.Style!.Value);
                        continue;
                    }

                    // The format of a row wins over the format of a column, so the crossing cells must exist.
                    for (var column = area.Left; column <= area.Right; column++)
                    {
                        Worksheet.CellAt(row, column);
                    }
                }
            }
            else if (area.IsEntireRows)
            {
                for (var row = area.Top; row <= area.Bottom; row++)
                {
                    var rowData = data.GetOrAddRow(row);
                    rowData.Style = Changed(rowData.Style ?? 0);
                }
            }
            else
            {
                for (var row = area.Top; row <= area.Bottom; row++)
                {
                    for (var column = area.Left; column <= area.Right; column++)
                    {
                        Worksheet.CellAt(row, column);
                    }
                }
            }

            foreach (var (_, _, cell) in data.CellsIn(area))
            {
                cell.Style = Changed(cell.Style);
            }
        }

        Worksheet.Workbook.Saved = false;

        uint Changed(uint style)
        {
            if (!results.TryGetValue(style, out var result))
            {
                result = change(style);
                results.Add(style, result);
            }

            return result;
        }
    }

    /// <summary>Characters with a format of their own would not show the change of the cell.</summary>
    private void ChangeCharacters(Action<S.Font> change)
    {
        foreach (var (_, _, cell) in CellAreas.SelectMany(Worksheet.Data.CellsIn))
        {
            if (cell.Value is RichText text)
            {
                var font = Styles.FontOf(cell.Style);
                cell.Value = RichText.FromRuns(text.ToRuns().Select(run => run.Font is null ? run : run.WithFont(font, change)));
            }
        }
    }

    private static int ToAngle(uint rotation) => rotation is > 90 and <= 180 ? 90 - (int)rotation : (int)rotation;

    private void ChangeAlignment(Action<S.Alignment> change) => ChangeFormat(style => Styles.WithAlignment(style, change));

    private T? Common<T>(Func<uint, T?> read)
    {
        var values = StylesInUse().Select(read).Distinct().Take(2).ToList();
        return values.Count == 1 ? values[0] : default;
    }

    /// <summary>Formats of all cells in the range, including cells that are not stored.</summary>
    private HashSet<uint> StylesInUse()
    {
        var styles = new HashSet<uint>();
        foreach (var area in CellAreas)
        {
            var stored = 0L;
            var storedInRow = new Dictionary<int, int>();
            foreach (var (row, _, cell) in Worksheet.Data.CellsIn(area))
            {
                styles.Add(cell.Style);
                storedInRow[row] = storedInRow.GetValueOrDefault(row) + 1;
                stored++;
            }

            if (stored == area.CellCount)
            {
                continue;
            }

            var formattedRows = 0;
            foreach (var (number, row) in Worksheet.Data.RowsIn(area.Top, area.Bottom).Where(item => item.Value.Style is not null))
            {
                formattedRows++;
                if (storedInRow.GetValueOrDefault(number) < area.ColumnCount)
                {
                    styles.Add(row.Style!.Value);
                }
            }

            if (formattedRows < area.RowCount)
            {
                styles.UnionWith(Worksheet.ColumnStore.StylesIn(area.Left, area.Right));
            }
        }

        return styles;
    }

    /// <summary>
    /// A line between two cells belongs to both of them. Each border therefore covers the cells on its two sides
    /// inside the range, and edges also clear nothing outside of it.
    /// </summary>
    private Border? FindBorder(XlBordersIndex index)
    {
        var targets = new List<(IFormatPart<S.Border>, XlBordersIndex)>();
        foreach (var area in CellAreas)
        {
            switch (index)
            {
                case XlBordersIndex.xlEdgeLeft:
                    Add(area with { Right = area.Left }, index);
                    break;
                case XlBordersIndex.xlEdgeRight:
                    Add(area with { Left = area.Right }, index);
                    break;
                case XlBordersIndex.xlEdgeTop:
                    Add(area with { Bottom = area.Top }, index);
                    break;
                case XlBordersIndex.xlEdgeBottom:
                    Add(area with { Top = area.Bottom }, index);
                    break;
                case XlBordersIndex.xlInsideVertical when area.ColumnCount > 1:
                    Add(area with { Right = area.Right - 1 }, XlBordersIndex.xlEdgeRight);
                    Add(area with { Left = area.Left + 1 }, XlBordersIndex.xlEdgeLeft);
                    break;
                case XlBordersIndex.xlInsideHorizontal when area.RowCount > 1:
                    Add(area with { Bottom = area.Bottom - 1 }, XlBordersIndex.xlEdgeBottom);
                    Add(area with { Top = area.Top + 1 }, XlBordersIndex.xlEdgeTop);
                    break;
                case XlBordersIndex.xlDiagonalDown or XlBordersIndex.xlDiagonalUp:
                    Add(area, index);
                    break;
            }
        }

        return targets.Count == 0 ? null : new Border(targets);

        void Add(CellArea cells, XlBordersIndex side)
        {
            var range = new Range(Worksheet, [cells]);
            targets.Add((
                new FormatPart<S.Border>(
                    Styles.Theme,
                    () => range.StylesInUse().Select(Styles.BorderOf).ToHashSet(),
                    change => range.ChangeFormat(style => Styles.WithBorder(style, change))),
                side));
        }
    }
}
