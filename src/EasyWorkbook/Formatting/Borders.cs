using System.Drawing;
using DocumentFormat.OpenXml;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>
/// Borders of a range, a style or a conditional format. Setting a property here changes all four sides of every
/// cell; <c>Borders[XlBordersIndex.xlEdgeBottom]</c> selects one border.
/// </summary>
public sealed class Borders
{
    private static readonly XlBordersIndex[] AllSides =
    [
        XlBordersIndex.xlEdgeLeft, XlBordersIndex.xlEdgeTop, XlBordersIndex.xlEdgeBottom, XlBordersIndex.xlEdgeRight,
        XlBordersIndex.xlInsideVertical, XlBordersIndex.xlInsideHorizontal,
    ];

    private readonly Func<XlBordersIndex, Border?> _find;

    /// <param name="find">Returns a border, or null when the owner has no such border.</param>
    internal Borders(Func<XlBordersIndex, Border?> find) => _find = find;

    /// <summary>Line style of all borders; null when they differ.</summary>
    public XlLineStyle? LineStyle
    {
        get => Common(border => border.LineStyle);
        set => ForEach(border => border.LineStyle = value);
    }

    /// <summary>Thickness of all borders; null when they differ.</summary>
    public XlBorderWeight? Weight
    {
        get => Common(border => border.Weight);
        set => ForEach(border => border.Weight = value);
    }

    /// <summary>Color of all borders; null when they differ or are automatic.</summary>
    public Color? Color
    {
        get => Common(border => border.Color);
        set => ForEach(border => border.Color = value);
    }

    private IEnumerable<Border> Sides => AllSides.Select(_find).OfType<Border>();

    /// <summary>Selects one border.</summary>
    /// <param name="Index">Which border.</param>
    public Border this[XlBordersIndex Index] =>
        _find(Index) ?? throw new ArgumentOutOfRangeException(nameof(Index), $"There is no {Index} border here.");

    private T? Common<T>(Func<Border, T?> read)
    {
        var values = Sides.Select(read).Distinct().Take(2).ToList();
        return values.Count == 1 ? values[0] : default;
    }

    private void ForEach(Action<Border> action)
    {
        foreach (var border in Sides)
        {
            action(border);
        }
    }
}

/// <summary>One border line.</summary>
public sealed class Border
{
    private static readonly (XlLineStyle Line, XlBorderWeight Weight, S.BorderStyleValues File)[] Styles =
    [
        (XlLineStyle.xlContinuous, XlBorderWeight.xlThin, S.BorderStyleValues.Thin),
        (XlLineStyle.xlContinuous, XlBorderWeight.xlHairline, S.BorderStyleValues.Hair),
        (XlLineStyle.xlContinuous, XlBorderWeight.xlMedium, S.BorderStyleValues.Medium),
        (XlLineStyle.xlContinuous, XlBorderWeight.xlThick, S.BorderStyleValues.Thick),
        (XlLineStyle.xlDash, XlBorderWeight.xlThin, S.BorderStyleValues.Dashed),
        (XlLineStyle.xlDash, XlBorderWeight.xlMedium, S.BorderStyleValues.MediumDashed),
        (XlLineStyle.xlDashDot, XlBorderWeight.xlThin, S.BorderStyleValues.DashDot),
        (XlLineStyle.xlDashDot, XlBorderWeight.xlMedium, S.BorderStyleValues.MediumDashDot),
        (XlLineStyle.xlDashDotDot, XlBorderWeight.xlThin, S.BorderStyleValues.DashDotDot),
        (XlLineStyle.xlDashDotDot, XlBorderWeight.xlMedium, S.BorderStyleValues.MediumDashDotDot),
        (XlLineStyle.xlDot, XlBorderWeight.xlThin, S.BorderStyleValues.Dotted),
        (XlLineStyle.xlDouble, XlBorderWeight.xlThick, S.BorderStyleValues.Double),
        (XlLineStyle.xlSlantDashDot, XlBorderWeight.xlMedium, S.BorderStyleValues.SlantDashDot),
    ];

    private readonly IReadOnlyList<(IFormatPart<S.Border> Part, XlBordersIndex Side)> _targets;

    /// <param name="targets">Cells that share the line, with the side on which each of them has it.</param>
    internal Border(IReadOnlyList<(IFormatPart<S.Border> Part, XlBordersIndex Side)> targets) => _targets = targets;

    /// <summary>Line style; <see cref="XlLineStyle.xlLineStyleNone"/> removes the line.</summary>
    public XlLineStyle? LineStyle
    {
        get => Read(border => (XlLineStyle?)StyleOf(border).Line);
        set => Change(border =>
        {
            var line = value ?? XlLineStyle.xlLineStyleNone;
            if (line == XlLineStyle.xlLineStyleNone)
            {
                border.Style = null;
                border.Color = null;
                return;
            }

            SetStyle(border, line, StyleOf(border).Weight);
        });
    }

    /// <summary>Thickness. A border without a line becomes continuous.</summary>
    public XlBorderWeight? Weight
    {
        get => Read(border => (XlBorderWeight?)StyleOf(border).Weight);
        set => Change(border =>
        {
            var line = StyleOf(border).Line;
            SetStyle(border, line == XlLineStyle.xlLineStyleNone ? XlLineStyle.xlContinuous : line, value ?? XlBorderWeight.xlThin);
        });
    }

    /// <summary>Color; null when automatic. A border without a line becomes continuous.</summary>
    public Color? Color
    {
        get => Read(border => CellColor.Resolve(border.Color, _targets[0].Part.Theme));
        set => Change(border =>
        {
            border.Style ??= S.BorderStyleValues.Thin;
            border.Color = value is { } color ? CellColor.Create<S.Color>(color) : new S.Color { Auto = true };
        });
    }

    private static (XlLineStyle Line, XlBorderWeight Weight) StyleOf(S.BorderPropertiesType border)
    {
        var stored = border.Style?.Value ?? S.BorderStyleValues.None;
        var match = Styles.FirstOrDefault(item => item.File == stored);
        return match.Line == 0 ? (XlLineStyle.xlLineStyleNone, XlBorderWeight.xlThin) : (match.Line, match.Weight);
    }

    private static void SetStyle(S.BorderPropertiesType border, XlLineStyle line, XlBorderWeight weight)
    {
        var matches = Styles.Where(item => item.Line == line).ToList();
        if (matches.Count == 0)
        {
            throw new ArgumentOutOfRangeException(nameof(line), $"{line} is not a border style.");
        }

        // Not every line exists in every thickness; Excel then uses the nearest one, which is listed first.
        border.Style = (matches.Find(item => item.Weight == weight) is { Line: not 0 } exact ? exact : matches[0]).File;
        border.Color ??= new S.Color { Auto = true };
    }

    /// <summary>Returns the element of a side, creating it when needed.</summary>
    private static S.BorderPropertiesType Element(S.Border border, XlBordersIndex side)
    {
        switch (side)
        {
            case XlBordersIndex.xlEdgeLeft:
                return border.LeftBorder ??= new S.LeftBorder();
            case XlBordersIndex.xlEdgeRight:
                return border.RightBorder ??= new S.RightBorder();
            case XlBordersIndex.xlEdgeTop:
                return border.TopBorder ??= new S.TopBorder();
            case XlBordersIndex.xlEdgeBottom:
                return border.BottomBorder ??= new S.BottomBorder();
            default:
                return border.DiagonalBorder ??= new S.DiagonalBorder();
        }
    }

    private static bool? DiagonalFlag(S.Border border, XlBordersIndex side) =>
        side == XlBordersIndex.xlDiagonalUp ? border.DiagonalUp?.Value ?? false
        : side == XlBordersIndex.xlDiagonalDown ? border.DiagonalDown?.Value ?? false
        : null;

    private T? Read<T>(Func<S.BorderPropertiesType, T?> read)
    {
        var empty = new S.LeftBorder();
        var values = _targets
            .SelectMany(target => target.Part.Read().Select(border =>
                read(DiagonalFlag(border, target.Side) == false ? empty : Element((S.Border)border.CloneNode(true), target.Side))))
            .Distinct()
            .Take(2)
            .ToList();
        return values.Count == 1 ? values[0] : default;
    }

    private void Change(Action<S.BorderPropertiesType> change)
    {
        foreach (var (part, side) in _targets)
        {
            part.Change(border =>
            {
                var element = Element(border, side);
                change(element);
                BooleanValue? isOn = element.Style is null ? null : true;
                if (side == XlBordersIndex.xlDiagonalUp)
                {
                    border.DiagonalUp = isOn;
                }
                else if (side == XlBordersIndex.xlDiagonalDown)
                {
                    border.DiagonalDown = isOn;
                }
            });
        }
    }
}
