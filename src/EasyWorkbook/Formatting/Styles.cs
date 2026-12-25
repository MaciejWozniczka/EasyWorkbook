using System.Drawing;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Cell styles of a workbook. Common built-in styles are added on first use.</summary>
public sealed class Styles : VbaNamedCollection<Style>
{
    private const string Normal = "Normal";

    /// <summary>Identifiers and looks of built-in styles, as defined by Excel.</summary>
    private static readonly Dictionary<string, (uint Id, Action<Style> Setup)> BuiltIn = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Comma"] = (3, style => style.NumberFormat = "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)"),
        ["Currency"] = (4, style => style.NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)"),
        ["Percent"] = (5, style => style.NumberFormat = "0%"),
        ["Title"] = (15, style => Heading(style, 18, null, null)),
        ["Heading 1"] = (16, style => Heading(style, 15, XlBorderWeight.xlThick, 0)),
        ["Heading 2"] = (17, style => Heading(style, 13, XlBorderWeight.xlThick, 0.5)),
        ["Heading 3"] = (18, style => Heading(style, 11, XlBorderWeight.xlMedium, 0.4)),
        ["Heading 4"] = (19, style => Heading(style, 11, null, null)),
        ["Total"] = (25, style =>
        {
            style.Font.Bold = true;
            style.Borders[XlBordersIndex.xlEdgeTop].LineStyle = XlLineStyle.xlContinuous;
            style.Borders[XlBordersIndex.xlEdgeBottom].LineStyle = XlLineStyle.xlDouble;
        }),
        ["Good"] = (26, style => Tone(style, 0x006100, 0xC6EFCE)),
        ["Bad"] = (27, style => Tone(style, 0x9C0006, 0xFFC7CE)),
        ["Neutral"] = (28, style => Tone(style, 0x9C6500, 0xFFEB9C)),
        ["Hyperlink"] = (8, style =>
        {
            style.Font.ThemeColor = XlThemeColor.xlThemeColorHyperlink;
            style.Font.Underline = XlUnderlineStyle.xlUnderlineStyleSingle;
        }),
    };

    private readonly StyleRegistry _registry;

    internal Styles(StyleRegistry registry) => _registry = registry;

    private protected override IReadOnlyList<Style> Items =>
        (_registry.Stylesheet.CellStyles?.Elements<S.CellStyle>() ?? []).Select(element => new Style(_registry, element)).ToList();

    /// <summary>Returns a style by name. Common built-in styles, such as Good or Percent, are always available.</summary>
    /// <param name="name">Name of the style; case is ignored.</param>
    public new Style this[string name]
    {
        get
        {
            if (Find(name) is { } existing)
            {
                return existing;
            }

            if (!BuiltIn.TryGetValue(name, out var definition))
            {
                throw new KeyNotFoundException($"There is no style named '{name}'.");
            }

            var style = Create(BuiltIn.Keys.First(key => key.Equals(name, StringComparison.OrdinalIgnoreCase)), definition.Id);
            definition.Setup(style);
            return style;
        }
    }

    /// <summary>Adds a style that starts as a copy of Normal.</summary>
    /// <param name="Name">Name of the new style.</param>
    public Style Add(string Name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Name);
        if (Find(Name) is not null || BuiltIn.ContainsKey(Name))
        {
            throw new ArgumentException($"A style named '{Name}' already exists.");
        }

        return Create(Name, builtInId: null);
    }

    internal string NameOf(uint formatId) =>
        _registry.Stylesheet.CellStyles?.Elements<S.CellStyle>().FirstOrDefault(item => item.FormatId?.Value == formatId)?.Name?.Value ?? Normal;

    private protected override string NameOf(Style item) => item.Name;

    private static void Heading(Style style, double size, XlBorderWeight? weight, double? tint)
    {
        style.Font.Bold = true;
        style.Font.Size = size;
        style.Font.ThemeColor = XlThemeColor.xlThemeColorLight2;
        if (weight is not null && tint is not null)
        {
            var border = style.Borders[XlBordersIndex.xlEdgeBottom];
            border.Weight = weight;
            border.Color = style.ThemeColorOf(XlThemeColor.xlThemeColorAccent1, tint.Value);
        }
    }

    private static void Tone(Style style, int font, int fill)
    {
        style.Font.Color = Color.FromArgb(255, Color.FromArgb(font));
        style.Interior.Color = Color.FromArgb(255, Color.FromArgb(fill));
    }

    private Style Create(string name, uint? builtInId)
    {
        var sheet = _registry.Stylesheet;
        var formats = sheet.CellStyleFormats ??= new S.CellStyleFormats(new S.CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 });
        var styles = sheet.CellStyles ??= new S.CellStyles(new S.CellStyle { Name = Normal, FormatId = 0, BuiltinId = 0 });
        formats.Append(formats.GetFirstChild<S.CellFormat>()!.CloneNode(true));
        formats.Count = (uint)formats.ChildElements.Count;
        var element = new S.CellStyle { Name = name, FormatId = formats.Count.Value - 1, BuiltinId = builtInId };
        styles.Append(element);
        styles.Count = (uint)styles.ChildElements.Count;
        return new Style(_registry, element);
    }
}

/// <summary>A named cell style. Set it up before assigning it to cells: later changes affect only new assignments.</summary>
public sealed class Style
{
    private readonly StyleRegistry _registry;
    private readonly S.CellStyle _element;

    internal Style(StyleRegistry registry, S.CellStyle element)
    {
        _registry = registry;
        _element = element;
    }

    /// <summary>Name of the style.</summary>
    public string Name => _element.Name?.Value ?? string.Empty;

    /// <summary>True for styles defined by Excel.</summary>
    public bool BuiltIn => _element.BuiltinId is not null;

    /// <summary>Font.</summary>
    public Font Font => new(new FormatPart<S.Font>(
        _registry.Theme, () => [_registry.Font(Format.FontId?.Value ?? 0)], change => _registry.ChangeFont(Format, change)));

    /// <summary>Fill.</summary>
    public Interior Interior => new(new FormatPart<S.Fill>(
        _registry.Theme, () => [_registry.Fill(Format.FillId?.Value ?? 0)], change => _registry.ChangeFill(Format, change)));

    /// <summary>Borders.</summary>
    public Borders Borders => new(index => index is XlBordersIndex.xlInsideHorizontal or XlBordersIndex.xlInsideVertical
        ? null
        : new Border([(
            new FormatPart<S.Border>(
                _registry.Theme, () => [_registry.Border(Format.BorderId?.Value ?? 0)], change => _registry.ChangeBorder(Format, change)),
            index)]));

    /// <summary>Number format.</summary>
    public string NumberFormat
    {
        get => _registry.CodeOf(Format.NumberFormatId?.Value ?? 0);
        set
        {
            ArgumentException.ThrowIfNullOrEmpty(value);
            Format.NumberFormatId = _registry.IdOf(value);
            Format.ApplyNumberFormat = true;
        }
    }

    private S.CellFormat Format => _registry.Stylesheet.CellStyleFormats!.Elements<S.CellFormat>().ElementAt((int)(_element.FormatId?.Value ?? 0));

    internal S.CellFormat ToCellFormat()
    {
        var format = (S.CellFormat)Format.CloneNode(true);
        format.FormatId = _element.FormatId?.Value ?? 0;
        return format;
    }

    internal Color ThemeColorOf(XlThemeColor color, double tint) => _registry.Theme.Resolve((uint)color - 1, tint);
}
