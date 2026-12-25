using System.Globalization;
using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;

namespace EasyWorkbook.Storage;

/// <summary>The theme of new workbooks, with the Office colors and Calibri.</summary>
internal static class DefaultTheme
{
    /// <summary>Colors in the order used by cell formats.</summary>
    public static int[] Colors { get; } =
        [0xFFFFFF, 0x000000, 0xE7E6E6, 0x44546A, 0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000, 0x5B9BD5, 0x70AD47, 0x0563C1, 0x954F72];

    public static A.Theme Create() => new(new A.ThemeElements(CreateColors(), CreateFonts(), CreateEffects())) { Name = "Office Theme" };

    private static A.ColorScheme CreateColors() => new(
        new A.Dark1Color(new A.SystemColor { Val = A.SystemColorValues.WindowText, LastColor = "000000" }),
        new A.Light1Color(new A.SystemColor { Val = A.SystemColorValues.Window, LastColor = "FFFFFF" }),
        Color<A.Dark2Color>(3),
        Color<A.Light2Color>(2),
        Color<A.Accent1Color>(4),
        Color<A.Accent2Color>(5),
        Color<A.Accent3Color>(6),
        Color<A.Accent4Color>(7),
        Color<A.Accent5Color>(8),
        Color<A.Accent6Color>(9),
        Color<A.Hyperlink>(10),
        Color<A.FollowedHyperlinkColor>(11)) { Name = "Office" };

    private static A.FontScheme CreateFonts() => new(Fonts<A.MajorFont>("Calibri Light"), Fonts<A.MinorFont>("Calibri")) { Name = "Office" };

    /// <summary>The schema requires three fills, lines, effects and background fills.</summary>
    private static A.FormatScheme CreateEffects() => new(
        new A.FillStyleList(Fill(), Fill(), Fill()),
        new A.LineStyleList(Line(6350), Line(12700), Line(19050)),
        new A.EffectStyleList(Effect(), Effect(), Effect()),
        new A.BackgroundFillStyleList(Fill(), Fill(), Fill())) { Name = "Office" };

    private static T Color<T>(int index)
        where T : OpenXmlCompositeElement, new()
    {
        var color = new T();
        color.Append(new A.RgbColorModelHex { Val = Colors[index].ToString("X6", CultureInfo.InvariantCulture) });
        return color;
    }

    private static T Fonts<T>(string name)
        where T : OpenXmlCompositeElement, new()
    {
        var fonts = new T();
        fonts.Append(new A.LatinFont { Typeface = name }, new A.EastAsianFont { Typeface = string.Empty }, new A.ComplexScriptFont { Typeface = string.Empty });
        return fonts;
    }

    private static A.SolidFill Fill() => new(new A.SchemeColor { Val = A.SchemeColorValues.PhColor });

    private static A.Outline Line(int width) => new(Fill(), new A.PresetDash { Val = A.PresetLineDashValues.Solid }) { Width = width };

    private static A.EffectStyle Effect() => new(new A.EffectList());
}
