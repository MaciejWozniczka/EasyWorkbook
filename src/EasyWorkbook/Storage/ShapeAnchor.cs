using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Position and size of a drawing in points, whichever way they are stored.</summary>
internal readonly record struct ShapeBounds(double Left, double Top, double Width, double Height);

/// <summary>Converts between points and the three kinds of anchors used by drawings.</summary>
internal static class ShapeAnchor
{
    private const double EmusPerPoint = 12700;

    /// <summary>Lists the anchors on a sheet, also those that Excel wraps for older versions, as it does with embedded objects.</summary>
    public static IEnumerable<OpenXmlCompositeElement> In(WorksheetPart part) => (part.DrawingsPart?.WorksheetDrawing?.ChildElements ?? default)
        .SelectMany(item => item is AlternateContent ? item.ChildElements.SelectMany(option => option.ChildElements) : [item])
        .Where(item => item is Xdr.TwoCellAnchor or Xdr.OneCellAnchor or Xdr.AbsoluteAnchor)
        .Cast<OpenXmlCompositeElement>();

    public static ShapeBounds Read(Worksheet sheet, OpenXmlElement anchor)
    {
        if (anchor is Xdr.AbsoluteAnchor absolute)
        {
            return new ShapeBounds(
                ToPoints(absolute.Position?.X), ToPoints(absolute.Position?.Y), ToPoints(absolute.Extent?.Cx), ToPoints(absolute.Extent?.Cy));
        }

        var (left, top) = Read(sheet, anchor.GetFirstChild<Xdr.FromMarker>()!);
        if (anchor.GetFirstChild<Xdr.ToMarker>() is { } to)
        {
            var (right, bottom) = Read(sheet, to);
            return new ShapeBounds(left, top, Math.Max(0, right - left), Math.Max(0, bottom - top));
        }

        var extent = anchor.GetFirstChild<Xdr.Extent>();
        return new ShapeBounds(left, top, ToPoints(extent?.Cx), ToPoints(extent?.Cy));
    }

    public static XlPlacement PlacementOf(OpenXmlElement anchor) => anchor switch
    {
        Xdr.AbsoluteAnchor => XlPlacement.xlFreeFloating,
        Xdr.TwoCellAnchor { EditAs.Value: var mode } when mode == Xdr.EditAsValues.Absolute => XlPlacement.xlFreeFloating,
        Xdr.TwoCellAnchor { EditAs.Value: var mode } when mode == Xdr.EditAsValues.OneCell => XlPlacement.xlMove,
        Xdr.TwoCellAnchor => XlPlacement.xlMoveAndSize,
        _ => XlPlacement.xlMove,
    };

    /// <summary>
    /// Creates an anchor. Only drawings that change size with cells are tied to two of them, so others keep their size
    /// when columns are resized later.
    /// </summary>
    public static OpenXmlCompositeElement Create(Worksheet sheet, ShapeBounds bounds, XlPlacement placement)
    {
        if (bounds.Width <= 0 || bounds.Height <= 0 || bounds.Left < 0 || bounds.Top < 0)
        {
            throw new ArgumentException("A drawing needs a positive size and a position on the sheet.");
        }

        var extent = new Xdr.Extent { Cx = ToEmus(bounds.Width), Cy = ToEmus(bounds.Height) };
        return placement switch
        {
            XlPlacement.xlFreeFloating => new Xdr.AbsoluteAnchor(
                new Xdr.Position { X = ToEmus(bounds.Left), Y = ToEmus(bounds.Top) }, extent, new Xdr.ClientData()),
            XlPlacement.xlMove => new Xdr.OneCellAnchor(Marker<Xdr.FromMarker>(sheet, bounds.Left, bounds.Top), extent, new Xdr.ClientData()),
            XlPlacement.xlMoveAndSize => new Xdr.TwoCellAnchor(
                Marker<Xdr.FromMarker>(sheet, bounds.Left, bounds.Top),
                Marker<Xdr.ToMarker>(sheet, bounds.Left + bounds.Width, bounds.Top + bounds.Height),
                new Xdr.ClientData()),
            _ => throw new ArgumentOutOfRangeException(nameof(placement)),
        };
    }

    private static T Marker<T>(Worksheet sheet, double left, double top)
        where T : Xdr.MarkerType, new()
    {
        var (row, rowOffset, column, columnOffset) = SheetGeometry.Locate(sheet, left, top);
        var marker = new T();
        marker.Append(
            new Xdr.ColumnId(Text(column - 1)), new Xdr.ColumnOffset(Text(ToEmus(columnOffset))),
            new Xdr.RowId(Text(row - 1)), new Xdr.RowOffset(Text(ToEmus(rowOffset))));
        return marker;
    }

    private static (double Left, double Top) Read(Worksheet sheet, Xdr.MarkerType marker)
    {
        var column = int.Parse(marker.ColumnId!.Text, CultureInfo.InvariantCulture) + 1;
        var row = int.Parse(marker.RowId!.Text, CultureInfo.InvariantCulture) + 1;
        return (
            SheetGeometry.Left(sheet, column) + (long.Parse(marker.ColumnOffset!.Text, CultureInfo.InvariantCulture) / EmusPerPoint),
            SheetGeometry.Top(sheet, row) + (long.Parse(marker.RowOffset!.Text, CultureInfo.InvariantCulture) / EmusPerPoint));
    }

    private static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);

    private static double ToPoints(Int64Value? emus) => (emus?.Value ?? 0) / EmusPerPoint;

    private static long ToEmus(double points) => (long)Math.Round(points * EmusPerPoint);
}
