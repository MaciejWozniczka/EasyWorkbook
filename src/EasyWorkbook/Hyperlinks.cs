using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Links of a range or worksheet.</summary>
public sealed class Hyperlinks : VbaCollection<Hyperlink>
{
    private readonly Range _range;

    internal Hyperlinks(Range range) => _range = range;

    private protected override IReadOnlyList<Hyperlink> Items =>
        (_range.Worksheet.Frame.GetFirstChild<S.Hyperlinks>()?.Elements<S.Hyperlink>() ?? [])
        .Where(element => AreaList.Overlap([A1.Parse(element.Reference!.Value!)], _range.CellAreas))
        .Select(element => new Hyperlink(_range.Worksheet, element))
        .ToList();

    /// <summary>Adds a link and formats the cell as one.</summary>
    /// <param name="Anchor">Cell that holds the link.</param>
    /// <param name="Address">Web address, e-mail address with <c>mailto:</c>, or file path. Empty for links within the workbook.</param>
    /// <param name="SubAddress">Place in the workbook, for example <c>Data!A1</c>.</param>
    /// <param name="ScreenTip">Text shown when the pointer is over the link.</param>
    /// <param name="TextToDisplay">Text of the cell. When omitted, existing contents are kept, or the address is shown.</param>
    public Hyperlink Add(Range Anchor, string Address, string? SubAddress = null, string? ScreenTip = null, string? TextToDisplay = null)
    {
        ArgumentNullException.ThrowIfNull(Anchor);
        ArgumentNullException.ThrowIfNull(Address);
        if (Anchor.Worksheet != _range.Worksheet)
        {
            throw new ArgumentException("The anchor must be on the same worksheet.", nameof(Anchor));
        }

        if (Address.Length == 0 && string.IsNullOrEmpty(SubAddress))
        {
            throw new ArgumentException("Give Address or SubAddress.");
        }

        var sheet = Anchor.Worksheet;
        string? relationshipId = null;
        if (Address.Length > 0)
        {
            if (!Uri.TryCreate(Address, UriKind.RelativeOrAbsolute, out var uri))
            {
                throw new ArgumentException($"'{Address}' is not a valid address.", nameof(Address));
            }

            relationshipId = sheet.Part.AddHyperlinkRelationship(uri, isExternal: true).Id;
        }

        Anchor.Hyperlinks.Delete();
        var element = new S.Hyperlink
        {
            Reference = Anchor.FirstArea.ToString(),
            Id = relationshipId.ToAttribute(),
            Location = SubAddress.ToAttribute(),
            Tooltip = ScreenTip.ToAttribute(),
        };
        sheet.Frame.GetOrAddChild<S.Hyperlinks>().Append(element);

        var cell = Anchor.Cells[1];
        var isEmpty = sheet.Data.Find(cell.Row, cell.Column)?.IsEmpty ?? true;
        if (TextToDisplay is not null || isEmpty)
        {
            // The apostrophe keeps text that starts with "=" from becoming a formula.
            cell.Value = "'" + (TextToDisplay ?? (Address.Length > 0 ? Address : SubAddress));
        }

        Anchor.Style = "Hyperlink";
        sheet.Workbook.Saved = false;
        return new Hyperlink(sheet, element);
    }

    /// <summary>Removes the links and keeps cell contents and formats.</summary>
    public void Delete()
    {
        foreach (var link in this)
        {
            link.Delete();
        }
    }
}

/// <summary>A link in a cell.</summary>
public sealed class Hyperlink
{
    private readonly Worksheet _sheet;
    private readonly S.Hyperlink _element;

    internal Hyperlink(Worksheet sheet, S.Hyperlink element)
    {
        _sheet = sheet;
        _element = element;
    }

    /// <summary>Cells that hold the link.</summary>
    public Range Range => _sheet.Range[_element.Reference!.Value!];

    /// <summary>Address outside the workbook, or an empty string.</summary>
    public string Address => _element.Id?.Value is { } id
        ? _sheet.Part.HyperlinkRelationships.FirstOrDefault(item => item.Id == id)?.Uri.OriginalString ?? string.Empty
        : string.Empty;

    /// <summary>Place in the workbook, or an empty string.</summary>
    public string SubAddress => _element.Location?.Value ?? string.Empty;

    /// <summary>Text shown when the pointer is over the link.</summary>
    public string ScreenTip
    {
        get => _element.Tooltip?.Value ?? string.Empty;
        set => _element.Tooltip = value.ToAttribute();
    }

    /// <summary>Removes the link and keeps cell contents and format.</summary>
    public void Delete()
    {
        var container = _element.Parent;
        _element.Remove();
        if (_element.Id?.Value is { } id && _sheet.Part.HyperlinkRelationships.FirstOrDefault(item => item.Id == id) is { } relationship)
        {
            _sheet.Part.DeleteReferenceRelationship(relationship);
        }

        if (container is { HasChildren: false })
        {
            container.Remove();
        }

        _sheet.Workbook.Saved = false;
    }
}
