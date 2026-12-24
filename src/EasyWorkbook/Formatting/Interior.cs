using System.Drawing;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Fill of cells, a style or a conditional format. Properties are null when cells of a range differ.</summary>
public sealed class Interior
{
    private static readonly EnumMap<XlPattern, S.PatternValues> Patterns = new(
        (XlPattern.xlPatternNone, S.PatternValues.None),
        (XlPattern.xlPatternSolid, S.PatternValues.Solid),
        (XlPattern.xlPatternGray50, S.PatternValues.MediumGray),
        (XlPattern.xlPatternGray75, S.PatternValues.DarkGray),
        (XlPattern.xlPatternGray25, S.PatternValues.LightGray),
        (XlPattern.xlPatternGray16, S.PatternValues.Gray125),
        (XlPattern.xlPatternGray8, S.PatternValues.Gray0625),
        (XlPattern.xlPatternHorizontal, S.PatternValues.DarkHorizontal),
        (XlPattern.xlPatternVertical, S.PatternValues.DarkVertical),
        (XlPattern.xlPatternDown, S.PatternValues.DarkDown),
        (XlPattern.xlPatternUp, S.PatternValues.DarkUp),
        (XlPattern.xlPatternChecker, S.PatternValues.DarkGrid),
        (XlPattern.xlPatternSemiGray75, S.PatternValues.DarkTrellis),
        (XlPattern.xlPatternLightHorizontal, S.PatternValues.LightHorizontal),
        (XlPattern.xlPatternLightVertical, S.PatternValues.LightVertical),
        (XlPattern.xlPatternLightDown, S.PatternValues.LightDown),
        (XlPattern.xlPatternLightUp, S.PatternValues.LightUp),
        (XlPattern.xlPatternGrid, S.PatternValues.LightGrid),
        (XlPattern.xlPatternCrissCross, S.PatternValues.LightTrellis));

    private readonly IFormatPart<S.Fill> _part;

    internal Interior(IFormatPart<S.Fill> part) => _part = part;

    /// <summary>Fill color. Null when there is no fill; setting null removes the fill.</summary>
    public Color? Color
    {
        get => _part.Common(fill => CellColor.Resolve(Foreground(fill), _part.Theme));
        set => SetColor(value is { } color ? CellColor.Create<S.ForegroundColor>(color) : null);
    }

    /// <summary>Color of the classic palette (1 to 56) or <see cref="XlColorIndex.xlColorIndexNone"/> for no fill.</summary>
    public XlColorIndex ColorIndex
    {
        get => CellColor.IndexOf(Color, XlColorIndex.xlColorIndexNone);
        set => SetColor(value is XlColorIndex.xlColorIndexNone or XlColorIndex.xlColorIndexAutomatic
            ? null
            : CellColor.Create<S.ForegroundColor>(value));
    }

    /// <summary>Theme color, or null when the color does not come from the theme.</summary>
    public XlThemeColor? ThemeColor
    {
        get => _part.Common(fill => (XlThemeColor?)(Foreground(fill)?.Theme?.Value + 1));
        set => SetColor(value is { } color ? CellColor.Create<S.ForegroundColor>(color) : null);
    }

    /// <summary>Makes the theme color darker (down to -1) or lighter (up to 1).</summary>
    public double? TintAndShade
    {
        get => _part.Common(fill => (double?)(Foreground(fill)?.Tint?.Value ?? 0));
        set => _part.Change(fill =>
        {
            if (Foreground(fill) is { } color)
            {
                color.Tint = value;
            }
        });
    }

    /// <summary>Fill pattern.</summary>
    public XlPattern? Pattern
    {
        get => _part.Common(fill => (XlPattern?)Patterns.Read(fill.PatternFill?.PatternType?.Value));
        set => _part.Change(fill =>
        {
            var pattern = PatternOf(fill);
            pattern.PatternType = Patterns[value ?? XlPattern.xlPatternNone];
            if (pattern.PatternType.Value == S.PatternValues.None)
            {
                pattern.RemoveAllChildren();
            }
        });
    }

    /// <summary>Color of the pattern lines or dots.</summary>
    public Color? PatternColor
    {
        get => _part.Common(fill => IsSolid(fill) ? null : CellColor.Resolve(fill.PatternFill?.ForegroundColor, _part.Theme));
        set => _part.Change(fill =>
        {
            if (!IsSolid(fill))
            {
                PatternOf(fill).ForegroundColor = value is { } color ? CellColor.Create<S.ForegroundColor>(color) : null;
            }
        });
    }

    /// <summary>
    /// The color users see as the fill. Files store it as the foreground of solid fills and as the background of
    /// patterns.
    /// </summary>
    private static S.ColorType? Foreground(S.Fill fill) =>
        IsSolid(fill) ? fill.PatternFill?.ForegroundColor : fill.PatternFill?.BackgroundColor;

    private static bool IsSolid(S.Fill fill) =>
        fill.PatternFill?.PatternType?.Value is not { } pattern || pattern == S.PatternValues.Solid || pattern == S.PatternValues.None;

    private static S.PatternFill PatternOf(S.Fill fill)
    {
        if (fill.PatternFill is null)
        {
            fill.RemoveAllChildren();
            fill.PatternFill = new S.PatternFill();
        }

        return fill.PatternFill;
    }

    private void SetColor(S.ForegroundColor? color) => _part.Change(fill =>
    {
        var pattern = PatternOf(fill);
        if (color is null)
        {
            pattern.RemoveAllChildren();
            pattern.PatternType = S.PatternValues.None;
        }
        else if (IsSolid(fill))
        {
            pattern.PatternType = S.PatternValues.Solid;
            pattern.ForegroundColor = (S.ForegroundColor)color.CloneNode(true);
            pattern.BackgroundColor = new S.BackgroundColor { Indexed = 64 };
        }
        else
        {
            pattern.BackgroundColor = new S.BackgroundColor { Rgb = color.Rgb?.Value, Theme = color.Theme?.Value, Tint = color.Tint?.Value };
        }
    });
}
