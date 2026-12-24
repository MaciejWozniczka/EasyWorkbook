using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>
/// The workbook's formats. Cells hold an index; changing a format looks up or adds the resulting combination,
/// so equal formats are stored once.
/// </summary>
internal sealed class StyleRegistry
{
    private readonly S.Stylesheet _stylesheet;
    private readonly InternTable<S.CellFormat> _formats;
    private readonly InternTable<S.Font> _fonts;
    private readonly InternTable<S.Fill> _fills;
    private readonly InternTable<S.Border> _borders;
    private readonly Dictionary<uint, string> _customCodes = [];
    private readonly Dictionary<uint, bool> _dateStyles = [];

    public StyleRegistry(WorkbookPart workbookPart)
    {
        var part = workbookPart.WorkbookStylesPart ?? workbookPart.AddNewPart<WorkbookStylesPart>();
        _stylesheet = part.Stylesheet ??= CreateDefault();
        _fonts = new InternTable<S.Font>(_stylesheet.Fonts ??= new S.Fonts(new S.Font()));
        _fills = new InternTable<S.Fill>(_stylesheet.Fills ??= new S.Fills(new S.Fill()));
        _borders = new InternTable<S.Border>(_stylesheet.Borders ??= new S.Borders(new S.Border()));
        _formats = new InternTable<S.CellFormat>(_stylesheet.CellFormats ??= new S.CellFormats(new S.CellFormat()));

        foreach (var format in _stylesheet.NumberingFormats?.Elements<S.NumberingFormat>() ?? [])
        {
            if (format is { NumberFormatId: { } id, FormatCode.Value: { } code })
            {
                _customCodes[id.Value] = code;
            }
        }
    }

    public string NumberFormat(uint style) => CodeOf(_formats[style].NumberFormatId?.Value ?? 0);

    public bool IsDate(uint style)
    {
        if (!_dateStyles.TryGetValue(style, out var isDate))
        {
            isDate = NumberFormats.IsDate(NumberFormat(style));
            _dateStyles.Add(style, isDate);
        }

        return isDate;
    }

    public bool HasTextPrefix(uint style) => _formats[style].QuotePrefix?.Value ?? false;

    public uint WithTextPrefix(uint style, bool value) =>
        HasTextPrefix(style) == value ? style : With(style, format => format.QuotePrefix = value ? true : null);

    public uint WithNumberFormat(uint style, string code) => WithNumberFormat(style, IdOf(code));

    public uint WithNumberFormat(uint style, uint id) => With(style, format =>
    {
        format.NumberFormatId = id;
        format.ApplyNumberFormat = true;
    });

    /// <summary>Finds or adds the equivalent of a format from another workbook.</summary>
    public uint Import(StyleRegistry source, uint style)
    {
        if (source == this)
        {
            return style;
        }

        var format = (S.CellFormat)source._formats[style].CloneNode(true);
        format.FormatId = 0;
        format.FontId = _fonts.Intern(source._fonts[format.FontId?.Value ?? 0]);
        format.FillId = _fills.Intern(source._fills[format.FillId?.Value ?? 0]);
        format.BorderId = _borders.Intern(source._borders[format.BorderId?.Value ?? 0]);
        format.NumberFormatId = IdOf(source.NumberFormat(style));
        return _formats.Intern(format);
    }

    /// <summary>Copies a partial format used by rules and tables from another workbook.</summary>
    public uint ImportDifferential(StyleRegistry source, uint index)
    {
        var format = source._stylesheet.DifferentialFormats?.Elements<S.DifferentialFormat>().ElementAtOrDefault((int)index);
        return AddDifferential(format is null ? new S.DifferentialFormat() : (S.DifferentialFormat)format.CloneNode(true));
    }

    public uint AddDifferential(S.DifferentialFormat format)
    {
        var formats = _stylesheet.DifferentialFormats ??= new S.DifferentialFormats();
        formats.Append(format);
        formats.Count = (uint)formats.ChildElements.Count;
        return formats.Count.Value - 1;
    }

    private uint With(uint style, Action<S.CellFormat> change)
    {
        var format = (S.CellFormat)_formats[style].CloneNode(true);
        change(format);
        return _formats.Intern(format);
    }

    private string CodeOf(uint id) =>
        _customCodes.TryGetValue(id, out var code) ? code : NumberFormats.BuiltInCode(id) ?? NumberFormats.General;

    private uint IdOf(string code)
    {
        if (NumberFormats.BuiltInId(code) is { } builtIn)
        {
            return builtIn;
        }

        foreach (var (existing, existingCode) in _customCodes)
        {
            if (existingCode == code)
            {
                return existing;
            }
        }

        var id = Math.Max(NumberFormats.FirstCustomId, _customCodes.Keys.DefaultIfEmpty().Max() + 1);
        _customCodes.Add(id, code);
        var formats = _stylesheet.NumberingFormats ??= new S.NumberingFormats();
        formats.Append(new S.NumberingFormat { NumberFormatId = id, FormatCode = code });
        formats.Count = (uint)formats.ChildElements.Count;
        return id;
    }

    private static S.Stylesheet CreateDefault() => new(
        new S.Fonts(new S.Font(
            new S.FontSize { Val = 11 },
            new S.Color { Theme = 1 },
            new S.FontName { Val = "Calibri" },
            new S.FontFamilyNumbering { Val = 2 },
            new S.FontScheme { Val = S.FontSchemeValues.Minor })) { Count = 1 },
        new S.Fills(
            new S.Fill(new S.PatternFill { PatternType = S.PatternValues.None }),
            new S.Fill(new S.PatternFill { PatternType = S.PatternValues.Gray125 })) { Count = 2 },
        new S.Borders(new S.Border(
            new S.LeftBorder(), new S.RightBorder(), new S.TopBorder(), new S.BottomBorder(), new S.DiagonalBorder())) { Count = 1 },
        new S.CellStyleFormats(new S.CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 }) { Count = 1 },
        new S.CellFormats(new S.CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0 }) { Count = 1 },
        new S.CellStyles(new S.CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });

    /// <summary>A list element whose children are looked up by index or by content.</summary>
    private sealed class InternTable<T>
        where T : OpenXmlElement
    {
        private readonly OpenXmlCompositeElement _container;
        private readonly List<T> _items;
        private readonly Dictionary<string, uint> _indexes = [];

        public InternTable(OpenXmlCompositeElement container)
        {
            _container = container;
            _items = container.Elements<T>().ToList();
            for (var index = 0; index < _items.Count; index++)
            {
                _indexes.TryAdd(_items[index].OuterXml, (uint)index);
            }
        }

        public T this[uint index] => index < _items.Count ? _items[(int)index] : _items[0];

        public uint Intern(T item)
        {
            var key = item.OuterXml;
            if (_indexes.TryGetValue(key, out var index))
            {
                return index;
            }

            var added = (T)item.CloneNode(true);
            index = (uint)_items.Count;
            _items.Add(added);
            _indexes.Add(key, index);
            _container.Append(added);
            _container.SetAttribute(new OpenXmlAttribute("count", string.Empty, _items.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)));
            return index;
        }
    }
}
