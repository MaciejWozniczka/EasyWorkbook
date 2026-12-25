using System.Drawing;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;

namespace EasyWorkbook.Storage;

/// <summary>Colors of the document theme in the order used by cell formats.</summary>
internal sealed class ThemeColors(WorkbookPart workbookPart)
{
    private int[]? _colors;

    public Color Resolve(uint index, double tint)
    {
        _colors ??= Read();
        var color = Color.FromArgb(unchecked((int)0xFF000000) | (index < _colors.Length ? _colors[index] : 0));
        return ApplyTint(color, tint);
    }

    private int[] Read()
    {
        if (workbookPart.ThemePart?.Theme?.ThemeElements?.ColorScheme is not { } scheme)
        {
            return DefaultTheme.Colors;
        }

        OpenXmlCompositeElement?[] items =
        [
            scheme.Light1Color, scheme.Dark1Color, scheme.Light2Color, scheme.Dark2Color,
            scheme.Accent1Color, scheme.Accent2Color, scheme.Accent3Color, scheme.Accent4Color, scheme.Accent5Color, scheme.Accent6Color,
            scheme.Hyperlink, scheme.FollowedHyperlinkColor,
        ];
        return items.Select((item, index) => Read(item) ?? DefaultTheme.Colors[index]).ToArray();
    }

    private static int? Read(OpenXmlCompositeElement? item)
    {
        var text = item?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value ?? item?.GetFirstChild<A.SystemColor>()?.LastColor?.Value;
        return int.TryParse(text, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value) ? value : null;
    }

    /// <summary>Lightens (tint above 0) or darkens (below 0) the way Excel does, by changing luminance.</summary>
    private static Color ApplyTint(Color color, double tint)
    {
        if (tint == 0)
        {
            return color;
        }

        var luminance = (double)color.GetBrightness();
        luminance = tint < 0 ? luminance * (1 + tint) : (luminance * (1 - tint)) + tint;
        return FromHsl(color.GetHue() / 360, color.GetSaturation(), Math.Clamp(luminance, 0, 1));
    }

    private static Color FromHsl(double hue, double saturation, double luminance)
    {
        var high = luminance < 0.5 ? luminance * (1 + saturation) : luminance + saturation - (luminance * saturation);
        var low = (2 * luminance) - high;
        return Color.FromArgb(Channel(hue + (1.0 / 3)), Channel(hue), Channel(hue - (1.0 / 3)));

        int Channel(double position)
        {
            position = position < 0 ? position + 1 : position > 1 ? position - 1 : position;
            var value = position switch
            {
                < 1.0 / 6 => low + ((high - low) * 6 * position),
                < 1.0 / 2 => high,
                < 2.0 / 3 => low + ((high - low) * ((2.0 / 3) - position) * 6),
                _ => low,
            };
            return (int)Math.Round(value * 255);
        }
    }
}
