using System.Text.RegularExpressions;
using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Defined names of a workbook or of a single worksheet.</summary>
public sealed partial class Names : VbaNamedCollection<Name>
{
    private readonly Workbook _workbook;
    private readonly Worksheet? _sheet;

    internal Names(Workbook workbook, Worksheet? sheet)
    {
        _workbook = workbook;
        _sheet = sheet;
    }

    private protected override IReadOnlyList<Name> Items =>
        (_workbook.Document.DefinedNames?.Elements<S.DefinedName>() ?? [])
        .Where(element => _sheet is null || element.LocalSheetId?.Value == Position)
        .Select(element => new Name(_workbook, element))
        .ToList();

    private uint Position => (uint)_workbook.Worksheets.IndexOfTab(_sheet!.Element);

    /// <summary>Adds a name, replacing one with the same text.</summary>
    /// <param name="Name">The name, for example <c>VatRate</c>.</param>
    /// <param name="RefersTo">A formula such as <c>"=Data!$A$1:$A$10"</c> or a <see cref="Range"/>.</param>
    /// <param name="Visible">When false, Excel does not list the name.</param>
    public Name Add(string Name, object RefersTo, bool Visible = true)
    {
        ArgumentNullException.ThrowIfNull(RefersTo);
        if (Name is null || !ValidName().IsMatch(Name) || A1.TryParse(Name, out _))
        {
            throw new ArgumentException($"'{Name}' is not a valid name.");
        }

        Find(Name)?.Delete();
        var element = new S.DefinedName
        {
            Name = Name,
            LocalSheetId = _sheet is null ? null : Position,
            Hidden = Visible ? null : true,
        };
        (_workbook.Document.DefinedNames ??= new S.DefinedNames()).Append(element);
        var name = new Name(_workbook, element);
        name.SetTarget(RefersTo);
        return name;
    }

    /// <summary>Copies a name of another sheet to this sheet.</summary>
    internal void AddCopy(S.DefinedName source, string text)
    {
        var element = (S.DefinedName)source.CloneNode(true);
        element.LocalSheetId = Position;
        element.Text = text;
        (_workbook.Document.DefinedNames ??= new S.DefinedNames()).Append(element);
    }

    private protected override string NameOf(Name item) =>
        _sheet is null ? item.NameLocal : item.Element.Name!.Value!;

    [GeneratedRegex(@"^[\p{L}_\\][\p{L}\p{N}_.\\?]{0,254}$")]
    private static partial Regex ValidName();
}

/// <summary>A defined name.</summary>
public sealed class Name
{
    private readonly Workbook _workbook;

    internal Name(Workbook workbook, S.DefinedName element)
    {
        _workbook = workbook;
        Element = element;
    }

    /// <summary>The name; names of a single worksheet are prefixed with it, as in <c>Data!Total</c>.</summary>
    public string NameLocal => Element.LocalSheetId?.Value is { } position
        ? $"{SheetName.Quote(SheetAt(position))}!{Element.Name!.Value}"
        : Element.Name!.Value!;

    /// <summary>The formula behind the name, with a leading equals sign.</summary>
    public string RefersTo
    {
        get => "=" + Element.Text;
        set => SetTarget(value);
    }

    /// <summary>The range behind the name.</summary>
    /// <exception cref="InvalidOperationException">The name does not refer to cells of this workbook.</exception>
    public Range RefersToRange => TryGetRange()
        ?? throw new InvalidOperationException($"'{NameLocal}' does not refer to a range.");

    /// <summary>When false, Excel does not list the name.</summary>
    public bool Visible
    {
        get => !(Element.Hidden?.Value ?? false);
        set
        {
            Element.Hidden = value ? null : true;
            _workbook.Saved = false;
        }
    }

    internal S.DefinedName Element { get; }

    /// <summary>Removes the name.</summary>
    public void Delete()
    {
        var container = Element.Parent;
        Element.Remove();
        if (container is { HasChildren: false })
        {
            container.Remove();
        }

        _workbook.MarkChanged();
    }

    internal void SetTarget(object target)
    {
        Element.Text = target switch
        {
            Range range => range.QualifiedAddress,
            string { Length: > 1 } text when text[0] == '=' => text[1..],
            string { Length: > 0 } text => text,
            _ => throw new ArgumentException("A name must refer to a formula or a range."),
        };
        _workbook.MarkChanged();
    }

    internal Range? TryGetRange()
    {
        Worksheet? sheet = null;
        var areas = new List<CellArea>();
        var isRange = true;
        var rest = Formulas.FormulaText.Rewrite(Element.Text, reference =>
        {
            var target = reference.Sheet is null || reference.IsExternal ? null : _workbook.Worksheets.Find(reference.Sheet);
            if (target is null || reference.Area is not { } area || (sheet is not null && sheet != target))
            {
                isRange = false;
                return reference;
            }

            sheet = target;
            areas.Add(area);
            return reference with { Sheet = null, First = null, Last = null };
        });
        return isRange && sheet is not null && rest.All(character => character is ',' or '(' or ')')
            ? new Range(sheet, [.. areas])
            : null;
    }

    private string SheetAt(uint position) =>
        _workbook.Document.Sheets!.Elements<S.Sheet>().ElementAt((int)position).Name!.Value!;
}
