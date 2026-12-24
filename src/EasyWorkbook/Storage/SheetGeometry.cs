using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>
/// Sizes of rows and columns. Widths assume Calibri 11, the default font, whose digits are 7 pixels wide.
/// </summary>
internal static class SheetGeometry
{
    public const double DefaultRowHeight = 15;
    public const double MaxRowHeight = 409.5;
    public const double MaxColumnWidth = 255;
    private const double PointsPerPixel = 0.75;
    private const double DefaultFileWidth = 9.140625;
    private const int DigitPixels = 7;
    private const int PaddingPixels = 5;

    /// <summary>Width in characters, as in ColumnWidth, to the width stored in files, which includes padding.</summary>
    public static double ToFileWidth(double characters) => PixelsOf(characters) / DigitPixels;

    public static double FromPixels(double pixels) => Math.Round(
        pixels < DigitPixels + PaddingPixels ? pixels / (DigitPixels + PaddingPixels) : (pixels - PaddingPixels) / DigitPixels, 2);

    public static double ColumnWidth(Worksheet sheet, int column) => FromPixels(Pixels(FileWidth(sheet, column)));

    /// <summary>Distance in points from the left edge of the sheet to a column.</summary>
    public static double Left(Worksheet sheet, int column) => Width(sheet, 1, column - 1);

    public static double Width(Worksheet sheet, int first, int last)
    {
        if (last < first)
        {
            return 0;
        }

        var pixels = (last - first + 1) * Pixels(DefaultWidth(sheet));
        foreach (var item in sheet.ColumnStore.In(first, last))
        {
            var count = Math.Min((int)item.Max!.Value, last) - Math.Max((int)item.Min!.Value, first) + 1;
            pixels += count * (Pixels(WidthOf(item, sheet)) - Pixels(DefaultWidth(sheet)));
        }

        return pixels * PointsPerPixel;
    }

    /// <summary>Distance in points from the top edge of the sheet to a row.</summary>
    public static double Top(Worksheet sheet, int row) => Height(sheet, 1, row - 1);

    public static double Height(Worksheet sheet, int first, int last)
    {
        if (last < first)
        {
            return 0;
        }

        var standard = StandardHeight(sheet);
        return ((last - first + 1) * standard)
            + sheet.Data.RowsIn(first, last).Sum(item => (item.Value.Hidden ? 0 : item.Value.Height ?? standard) - standard);
    }

    public static double RowHeight(Worksheet sheet, int row) => Height(sheet, row, row);

    public static double StandardHeight(Worksheet sheet) =>
        sheet.Frame.GetFirstChild<S.SheetFormatProperties>()?.DefaultRowHeight?.Value ?? DefaultRowHeight;

    /// <summary>Finds the cell under a point and how far into it the point is.</summary>
    public static (int Row, double RowOffset, int Column, double ColumnOffset) Locate(Worksheet sheet, double left, double top)
    {
        var column = 1;
        while (column < CellArea.MaxColumn && Width(sheet, column, column) is var width && left >= width)
        {
            left -= width;
            column++;
        }

        var row = 1;
        while (row < CellArea.MaxRow && RowHeight(sheet, row) is var height && top >= height)
        {
            top -= height;
            row++;
        }

        return (row, Math.Max(0, top), column, Math.Max(0, left));
    }

    private static double PixelsOf(double characters) => characters < 1
        ? Math.Round(characters * (DigitPixels + PaddingPixels))
        : Math.Round((characters * DigitPixels) + PaddingPixels);

    private static double Pixels(double fileWidth) => Math.Truncate((fileWidth * DigitPixels) + 0.5);

    private static double FileWidth(Worksheet sheet, int column) =>
        sheet.ColumnStore.Find(column) is { } item ? WidthOf(item, sheet) : DefaultWidth(sheet);

    private static double WidthOf(S.Column column, Worksheet sheet) =>
        column.Hidden?.Value == true ? 0 : column.Width?.Value ?? DefaultWidth(sheet);

    private static double DefaultWidth(Worksheet sheet)
    {
        var format = sheet.Frame.GetFirstChild<S.SheetFormatProperties>();
        return format?.DefaultColumnWidth?.Value
            ?? (format?.BaseColumnWidth?.Value is { } characters ? ToFileWidth(characters) : DefaultFileWidth);
    }
}
