using System.Drawing;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Font of cells, a style or a conditional format. Properties are null when cells of a range differ.</summary>
public sealed class Font
{
    private static readonly EnumMap<XlUnderlineStyle, S.UnderlineValues> Underlines = new(
        (XlUnderlineStyle.xlUnderlineStyleNone, S.UnderlineValues.None),
        (XlUnderlineStyle.xlUnderlineStyleSingle, S.UnderlineValues.Single),
        (XlUnderlineStyle.xlUnderlineStyleDouble, S.UnderlineValues.Double),
        (XlUnderlineStyle.xlUnderlineStyleSingleAccounting, S.UnderlineValues.SingleAccounting),
        (XlUnderlineStyle.xlUnderlineStyleDoubleAccounting, S.UnderlineValues.DoubleAccounting));

    private readonly IFormatPart<S.Font> _part;

    internal Font(IFormatPart<S.Font> part) => _part = part;

    /// <summary>Font name, for example Calibri.</summary>
    public string? Name
    {
        get => _part.Common(font => font.GetFirstChild<S.FontName>()?.Val?.Value);
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            _part.Change(font =>
            {
                font.SetChild(new S.FontName { Val = value });

                // The scheme and family describe the previous font and would override the name.
                font.RemoveAllChildren<S.FontScheme>();
                font.RemoveAllChildren<S.FontFamilyNumbering>();
            });
        }
    }

    /// <summary>Size in points.</summary>
    public double? Size
    {
        get => _part.Common(font => font.GetFirstChild<S.FontSize>()?.Val?.Value);
        set
        {
            if (value is not (>= 1 and <= 409))
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Font size must be from 1 to 409.");
            }

            _part.Change(font => font.SetChild(new S.FontSize { Val = value.Value }));
        }
    }

    /// <summary>Bold.</summary>
    public bool? Bold
    {
        get => IsOn<S.Bold>();
        set => _part.Change(font => font.SetChild(value == true ? new S.Bold() : null));
    }

    /// <summary>Italic.</summary>
    public bool? Italic
    {
        get => IsOn<S.Italic>();
        set => _part.Change(font => font.SetChild(value == true ? new S.Italic() : null));
    }

    /// <summary>Strikethrough.</summary>
    public bool? Strikethrough
    {
        get => IsOn<S.Strike>();
        set => _part.Change(font => font.SetChild(value == true ? new S.Strike() : null));
    }

    /// <summary>Underline.</summary>
    public XlUnderlineStyle? Underline
    {
        get => _part.Common(font => (XlUnderlineStyle?)(font.GetFirstChild<S.Underline>() is { } line
            ? Underlines.Read(line.Val?.Value ?? S.UnderlineValues.Single)
            : XlUnderlineStyle.xlUnderlineStyleNone));
        set => _part.Change(font => font.SetChild(value is null or XlUnderlineStyle.xlUnderlineStyleNone
            ? null
            : new S.Underline { Val = Underlines[value.Value] }));
    }

    /// <summary>Superscript.</summary>
    public bool? Superscript
    {
        get => HasPosition(S.VerticalAlignmentRunValues.Superscript);
        set => SetPosition(value, S.VerticalAlignmentRunValues.Superscript);
    }

    /// <summary>Subscript.</summary>
    public bool? Subscript
    {
        get => HasPosition(S.VerticalAlignmentRunValues.Subscript);
        set => SetPosition(value, S.VerticalAlignmentRunValues.Subscript);
    }

    /// <summary>Text color. Null for the automatic color.</summary>
    public Color? Color
    {
        get => _part.Common(font => CellColor.Resolve(font.GetFirstChild<S.Color>(), _part.Theme));
        set => SetColor(value is { } color ? CellColor.Create<S.Color>(color) : null);
    }

    /// <summary>Color of the classic palette (1 to 56) or <see cref="XlColorIndex.xlColorIndexAutomatic"/>.</summary>
    public XlColorIndex ColorIndex
    {
        get => CellColor.IndexOf(Color, XlColorIndex.xlColorIndexAutomatic);
        set => SetColor(value == XlColorIndex.xlColorIndexAutomatic ? null : CellColor.Create<S.Color>(value));
    }

    /// <summary>Theme color, or null when the color does not come from the theme.</summary>
    public XlThemeColor? ThemeColor
    {
        get => _part.Common(font => (XlThemeColor?)(font.GetFirstChild<S.Color>()?.Theme?.Value + 1));
        set => SetColor(value is { } color ? CellColor.Create<S.Color>(color) : null);
    }

    /// <summary>Makes the theme color darker (down to -1) or lighter (up to 1).</summary>
    public double? TintAndShade
    {
        get => _part.Common(font => (double?)(font.GetFirstChild<S.Color>()?.Tint?.Value ?? 0));
        set => _part.Change(font =>
        {
            if (font.GetFirstChild<S.Color>() is { } color)
            {
                color.Tint = value;
            }
        });
    }

    private bool? IsOn<T>()
        where T : S.BooleanPropertyType =>
        _part.Common(font => (bool?)(font.GetFirstChild<T>() is { } element && (element.Val?.Value ?? true)));

    private bool? HasPosition(S.VerticalAlignmentRunValues position) =>
        _part.Common(font => (bool?)(font.GetFirstChild<S.VerticalTextAlignment>()?.Val?.Value == position));

    private void SetPosition(bool? value, S.VerticalAlignmentRunValues position) =>
        _part.Change(font => font.SetChild(value == true ? new S.VerticalTextAlignment { Val = position } : null));

    private void SetColor(S.Color? color) => _part.Change(font => font.SetChild((S.Color?)color?.CloneNode(true)));
}
