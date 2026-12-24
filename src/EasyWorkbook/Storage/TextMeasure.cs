namespace EasyWorkbook.Storage;

/// <summary>
/// Estimates the size of text without the font files. Letters use the proportions of Calibri; other fonts are
/// scaled by a typical ratio.
/// </summary>
internal static class TextMeasure
{
    private const double UnitsPerEm = 2048;
    private const double PixelsPerPoint = 96.0 / 72;
    private const double AverageLetter = 1060;
    private const double WideLetter = 2048;
    private const double BoldRatio = 1.05;
    private const double LineHeightRatio = 15.0 / 11;

    /// <summary>Widths of the characters from space to tilde.</summary>
    private static readonly short[] Widths =
    [
        463, 667, 821, 1020, 1038, 1464, 1397, 452, 621, 621, 1020, 1020, 511, 627, 517, 791,
        1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 548, 548, 1020, 1020, 1020, 949,
        1831, 1185, 1114, 1092, 1260, 1000, 941, 1292, 1276, 516, 653, 1064, 861, 1751, 1322, 1356,
        1058, 1378, 1112, 941, 998, 1314, 1162, 1822, 1063, 998, 959, 628, 791, 628, 1020, 1020,
        596, 981, 1076, 866, 1076, 1019, 625, 964, 1076, 470, 490, 931, 470, 1636, 1076, 1080,
        1076, 1076, 714, 801, 686, 1076, 925, 1464, 887, 927, 809, 644, 943, 644, 1020,
    ];

    private static readonly Dictionary<string, double> FontRatios = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Calibri"] = 1,
        ["Aptos"] = 1.08,
        ["Aptos Narrow"] = 1,
        ["Times New Roman"] = 1,
        ["Segoe UI"] = 1.13,
        ["Courier New"] = 1.25,
        ["Consolas"] = 1.15,
        ["Verdana"] = 1.28,
        ["Tahoma"] = 1.12,
    };

    /// <summary>Width in pixels of the longest line.</summary>
    public static double Width(string text, string? fontName, double size, bool bold)
    {
        var units = text.Split('\n').Max(line => line.Sum(UnitsOf));
        return units / UnitsPerEm * size * PixelsPerPoint * FontRatios.GetValueOrDefault(fontName ?? string.Empty, 1.12) * (bold ? BoldRatio : 1);
    }

    /// <summary>Height in points of the given number of lines.</summary>
    public static double Height(int lines, double size) => Math.Ceiling(lines * size * LineHeightRatio * 4 / 3) * 3 / 4;

    private static double UnitsOf(char character) =>
        character is >= ' ' and <= '~' ? Widths[character - ' '] : character < '\u1100' ? AverageLetter : WideLetter;
}
