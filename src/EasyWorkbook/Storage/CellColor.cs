using System.Drawing;
using System.Globalization;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Converts between colors and the color elements of cell formats.</summary>
internal static class CellColor
{
    private const uint AutomaticIndex = 64;

    /// <summary>The classic 56-color palette, selected by ColorIndex 1 to 56.</summary>
    private static readonly int[] Palette =
    [
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000,
        0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF,
        0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99,
        0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
        0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
    ];

    public static T Create<T>(Color color)
        where T : S.ColorType, new() => new() { Rgb = color.ToArgb().ToString("X8", CultureInfo.InvariantCulture) };

    public static T Create<T>(XlThemeColor color, double tint = 0)
        where T : S.ColorType, new() => new() { Theme = (uint)color - 1, Tint = tint == 0 ? null : tint };

    public static T Create<T>(XlColorIndex index)
        where T : S.ColorType, new() => index == XlColorIndex.xlColorIndexAutomatic
            ? new T { Auto = true }
            : Create<T>(FromPalette(index));

    /// <summary>The same color as a different element, for example a foreground color as a background color.</summary>
    public static T Copy<T>(S.ColorType color)
        where T : S.ColorType, new()
    {
        var copy = new T();
        copy.SetAttributes(color.GetAttributes());
        return copy;
    }

    public static Color? Resolve(S.ColorType? color, ThemeColors theme)
    {
        if (color is null || color.Auto?.Value == true || color.Indexed?.Value >= AutomaticIndex)
        {
            return null;
        }

        if (color.Theme?.Value is { } index)
        {
            return theme.Resolve(index, color.Tint?.Value ?? 0);
        }

        if (color.Indexed?.Value is { } indexed)
        {
            // File indexes 0-7 repeat 8-15; ColorIndex starts at 1.
            return Opaque(Palette[indexed < 8 ? indexed : indexed - 8]);
        }

        return int.TryParse(color.Rgb?.Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb) ? Opaque(rgb) : null;
    }

    public static XlColorIndex IndexOf(Color? color, XlColorIndex whenMissing)
    {
        if (color is not { } value)
        {
            return whenMissing;
        }

        var nearest = Enumerable.Range(0, Palette.Length).MinBy(index => Distance(Opaque(Palette[index]), value));
        return (XlColorIndex)(nearest + 1);
    }

    private static Color FromPalette(XlColorIndex index) => (int)index is >= 1 and <= 56
        ? Opaque(Palette[(int)index - 1])
        : throw new ArgumentOutOfRangeException(nameof(index), "ColorIndex must be from 1 to 56, xlColorIndexNone or xlColorIndexAutomatic.");

    private static Color Opaque(int rgb) => Color.FromArgb(unchecked((int)0xFF000000) | rgb);

    private static int Distance(Color left, Color right)
    {
        var (red, green, blue) = (left.R - right.R, left.G - right.G, left.B - right.B);
        return (red * red) + (green * green) + (blue * blue);
    }
}
