using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>A snapshot of cells, possibly from several areas, that can be pasted elsewhere, also over its own source.</summary>
internal sealed class CellBlock
{
    private readonly Worksheet _source;
    private readonly CellArea _bounds;
    private readonly RuleBlock _rules;
    private readonly List<(int Row, int Column, Cell Cell, int FromRow, int FromColumn)> _cells = [];
    private readonly List<(int Row, RowData Data)> _rows = [];
    private readonly List<(int First, int Last, S.Column Column)> _columns = [];

    public CellBlock(Worksheet source, IReadOnlyList<BlockPart> parts)
    {
        _source = source;
        _bounds = BlockPart.Bounds(parts);
        _rules = new RuleBlock(source, parts);
        foreach (var (area, row, column) in parts)
        {
            Read(area, row, column);
        }
    }

    public int RowCount => _bounds.RowCount;

    public int ColumnCount => _bounds.ColumnCount;

    /// <summary>Fills an area, whose size is a multiple of the block, with copies of the block.</summary>
    public void Paste(Worksheet target, CellArea area, XlPasteType type, bool transpose)
    {
        Clear(target, area, type);
        var withFormats = type is XlPasteType.xlPasteAll or XlPasteType.xlPasteFormats;
        if (withFormats)
        {
            _rules.Paste(target, area, transpose, withValidation: type == XlPasteType.xlPasteAll);
        }

        foreach (var copy in BlockPart.Tiles(_bounds, area, transpose))
        {
            if (withFormats)
            {
                PasteLines(target, copy);
            }

            PasteCells(target, copy.Top, copy.Left, type, transpose);
        }
    }

    private void PasteCells(Worksheet target, int top, int left, XlPasteType type, bool transpose)
    {
        foreach (var (sourceRow, sourceColumn, source, fromRow, fromColumn) in _cells)
        {
            var (row, column) = transpose ? (top + sourceColumn, left + sourceRow) : (top + sourceRow, left + sourceColumn);
            var cell = target.CellAt(row, column);
            if (type is XlPasteType.xlPasteAll or XlPasteType.xlPasteFormats)
            {
                cell.Style = target.Workbook.StyleRegistry.Import(_source.Workbook.StyleRegistry, source.Style);
            }

            switch (type)
            {
                case XlPasteType.xlPasteAll or XlPasteType.xlPasteFormulas when !source.IsSpillResult:
                    cell.SetContent(source.Value, ShiftFormula(source.Formula, row, column, fromRow, fromColumn));
                    if (cell.Formula is not null)
                    {
                        cell.Value = null;
                        cell.CellMetadata = source.CellMetadata;
                        DynamicArrays.Import(cell, target.Workbook.Part);
                        if (cell.IsSpilling)
                        {
                            cell.Formula = cell.Formula with { ArrayReference = A1.CellName(row, column) };
                        }
                    }

                    break;
                case XlPasteType.xlPasteValues:
                    cell.SetContent(source.Formula is null || source.Value is not null
                        ? source.Value
                        : throw new InvalidOperationException(
                            $"The formula in {_source.Name}!{A1.CellName(fromRow, fromColumn)} has no result yet, so its value cannot be pasted."), null);
                    break;
            }
        }
    }

    private void Read(CellArea area, int firstRow, int firstColumn)
    {
        _cells.AddRange(_source.Data.CellsIn(area).Select(item =>
            (item.Row - area.Top + firstRow, item.Column - area.Left + firstColumn, item.Cell.Clone(), item.Row, item.Column)));
        if (area.IsEntireRows)
        {
            foreach (var (row, data) in _source.Data.RowsIn(area.Top, area.Bottom))
            {
                var copy = new RowData();
                copy.CopyPropertiesFrom(data);
                _rows.Add((row - area.Top + firstRow, copy));
            }
        }

        if (area.IsEntireColumns)
        {
            foreach (var column in _source.ColumnStore.In(area.Left, area.Right))
            {
                _columns.Add((
                    Math.Max((int)column.Min!.Value, area.Left) - area.Left + firstColumn,
                    Math.Min((int)column.Max!.Value, area.Right) - area.Left + firstColumn,
                    (S.Column)column.CloneNode(true)));
            }
        }
    }

    private static CellFormula? ShiftFormula(CellFormula? formula, int row, int column, int fromRow, int fromColumn)
    {
        if (formula is null or { RawXml: not null })
        {
            return null;
        }

        return formula.Offset(row - fromRow, column - fromColumn);
    }

    private static void Clear(Worksheet target, CellArea area, XlPasteType type)
    {
        if (type == XlPasteType.xlPasteAll)
        {
            target.Data.Remove(area);
            return;
        }

        foreach (var (_, _, cell) in target.Data.CellsIn(area))
        {
            if (type == XlPasteType.xlPasteFormats)
            {
                cell.Style = 0;
            }
            else
            {
                cell.SetContent(null, null);
            }
        }
    }

    private void PasteLines(Worksheet target, CellArea area)
    {
        if (_bounds.IsEntireRows)
        {
            foreach (var (_, data) in target.Data.RowsIn(area.Top, area.Bottom))
            {
                data.CopyPropertiesFrom(new RowData());
            }
        }

        foreach (var (row, data) in _rows)
        {
            var copy = target.Data.GetOrAddRow(area.Top + row);
            copy.CopyPropertiesFrom(data);
            copy.Style = data.Style is { } style ? target.Workbook.StyleRegistry.Import(_source.Workbook.StyleRegistry, style) : null;
        }

        foreach (var (first, last, column) in _columns)
        {
            target.ColumnStore.Update(area.Left + first, area.Left + last, item =>
            {
                item.Width = column.Width?.Value;
                item.CustomWidth = column.CustomWidth?.Value;
                item.Hidden = column.Hidden?.Value;
                item.Style = column.Style is { } style ? target.Workbook.StyleRegistry.Import(_source.Workbook.StyleRegistry, style.Value) : null;
            });
        }
    }
}
