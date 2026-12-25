using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Worksheets of a workbook in tab order.</summary>
public sealed class Sheets : VbaNamedCollection<Worksheet>
{
    private readonly Workbook _workbook;
    private readonly List<Worksheet> _items = [];

    internal Sheets(Workbook workbook)
    {
        _workbook = workbook;
        foreach (var element in Tabs.Elements<S.Sheet>())
        {
            if (workbook.Part.GetPartById(element.Id!.Value!) is WorksheetPart part)
            {
                _items.Add(new Worksheet(workbook, element, part));
            }
        }
    }

    internal Worksheet Active
    {
        get
        {
            var tab = View.ActiveTab?.Value ?? 0;
            var element = Tabs.Elements<S.Sheet>().ElementAtOrDefault((int)tab);
            return _items.Find(sheet => sheet.Element == element)
                ?? _items.Find(sheet => sheet.Visible == XlSheetVisibility.xlSheetVisible)
                ?? _items[0];
        }
    }

    private protected override IReadOnlyList<Worksheet> Items => _items;

    private S.Sheets Tabs => _workbook.Document.Sheets ??= new S.Sheets();

    private S.WorkbookView View
    {
        get
        {
            var views = _workbook.Document.BookViews ??= new S.BookViews();
            return views.GetFirstChild<S.WorkbookView>() ?? views.AppendChild(new S.WorkbookView());
        }
    }

    /// <summary>Adds empty worksheets and activates the first of them.</summary>
    /// <param name="Before">Sheet before which to add. By default, the active sheet.</param>
    /// <param name="After">Sheet after which to add.</param>
    /// <param name="Count">Number of sheets to add.</param>
    /// <returns>The first added sheet.</returns>
    public Worksheet Add(Worksheet? Before = null, Worksheet? After = null, int Count = 1)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(Count, 1);
        if (Before is null && After is null)
        {
            Before = Active;
        }

        Worksheet? first = null;
        for (var number = 0; number < Count; number++)
        {
            var sheet = Append(NextName());
            Place(sheet, Before, After);
            After = sheet;
            Before = null;
            first ??= sheet;
        }

        first!.Activate();
        return first;
    }

    internal Worksheet Append(string name)
    {
        var part = _workbook.Part.AddNewPart<WorksheetPart>();
        var frame = new S.Worksheet(new S.SheetViews(new S.SheetView { WorkbookViewId = 0 }), new S.SheetData());
        return Append(name, part, frame, new Storage.SheetData());
    }

    internal Worksheet Append(string name, WorksheetPart part, S.Worksheet frame, Storage.SheetData data)
    {
        var id = Tabs.Elements<S.Sheet>().Select(item => item.SheetId!.Value).DefaultIfEmpty().Max() + 1;
        var element = new S.Sheet { Name = name, SheetId = id, Id = _workbook.Part.GetIdOfPart(part) };
        Tabs.Append(element);
        var sheet = new Worksheet(_workbook, element, part, frame, data);
        _items.Add(sheet);
        _workbook.Saved = false;
        return sheet;
    }

    /// <summary>Moves a tab next to another one, or to the end when neither neighbour is given.</summary>
    internal void Place(Worksheet sheet, Worksheet? before, Worksheet? after)
    {
        if (before is not null && after is not null)
        {
            throw new ArgumentException("Give either Before or After, not both.");
        }

        var neighbour = before ?? after;
        if (neighbour == sheet)
        {
            return;
        }

        if (neighbour is not null && neighbour.Workbook != _workbook)
        {
            throw new ArgumentException("The other sheet belongs to a different workbook.");
        }

        ChangeTabs(() =>
        {
            sheet.Element.Remove();
            if (before is not null)
            {
                before.Element.InsertBeforeSelf(sheet.Element);
            }
            else if (after is not null)
            {
                after.Element.InsertAfterSelf(sheet.Element);
            }
            else
            {
                Tabs.Append(sheet.Element);
            }
        });
    }

    internal void Delete(Worksheet sheet)
    {
        if (sheet.Visible == XlSheetVisibility.xlSheetVisible
            && _items.Count(item => item.Visible == XlSheetVisibility.xlSheetVisible) == 1)
        {
            throw new InvalidOperationException("A workbook must contain at least one visible worksheet.");
        }

        if (_workbook.HasVBProject && sheet.CodeName.Length > 0)
        {
            _workbook.VBProject.RemoveDocument(sheet.CodeName);
        }

        Storage.WorkbookReferences.DeleteSheet(_workbook, sheet.Name);
        _items.Remove(sheet);
        ChangeTabs(sheet.Element.Remove);
        _workbook.HasUnusedPivotCaches |= sheet.Part.PivotTableParts.Any();
        _workbook.Part.DeletePart(sheet.Part);
        _workbook.MarkChanged();
    }

    internal void Activate(Worksheet sheet)
    {
        if (sheet.Visible != XlSheetVisibility.xlSheetVisible)
        {
            throw new InvalidOperationException($"The hidden sheet '{sheet.Name}' cannot be activated.");
        }

        View.ActiveTab = (uint)IndexOfTab(sheet.Element);
        View.FirstSheet = null;
        foreach (var item in _items)
        {
            item.IsTabSelected = item == sheet;
        }
    }

    internal int IndexOfTab(S.Sheet element) => Tabs.Elements<S.Sheet>().TakeWhile(item => item != element).Count();

    /// <summary>Returns a free name such as "Data (2)".</summary>
    internal string CopyName(string name)
    {
        for (var number = 2; ; number++)
        {
            var suffix = $" ({number})";
            var candidate = name[..Math.Min(name.Length, 31 - suffix.Length)] + suffix;
            if (!IsUsed(candidate))
            {
                return candidate;
            }
        }
    }

    internal bool IsUsed(string name) => Tabs.Elements<S.Sheet>()
        .Any(item => string.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase));

    private protected override string NameOf(Worksheet item) => item.Name;

    private string NextName()
    {
        var number = _items.Count + 1;
        while (IsUsed($"Sheet{number}"))
        {
            number++;
        }

        return $"Sheet{number}";
    }

    /// <summary>Names and the active tab point at sheets by position, so they are remapped after tabs change.</summary>
    private void ChangeTabs(Action change)
    {
        var before = Tabs.Elements<S.Sheet>().ToList();
        var active = before.ElementAtOrDefault((int)(View.ActiveTab?.Value ?? 0));
        change();
        var after = Tabs.Elements<S.Sheet>().ToList();

        foreach (var name in _workbook.Document.DefinedNames?.Elements<S.DefinedName>().ToList() ?? [])
        {
            if (name.LocalSheetId?.Value is not { } position)
            {
                continue;
            }

            var index = after.IndexOf(before[(int)position]);
            if (index < 0)
            {
                name.Remove();
            }
            else
            {
                name.LocalSheetId = (uint)index;
            }
        }

        if (_workbook.Document.DefinedNames is { HasChildren: false } empty)
        {
            empty.Remove();
        }

        var activeIndex = active is null ? -1 : after.IndexOf(active);
        View.ActiveTab = (uint)Math.Max(0, activeIndex);
        View.FirstSheet = null;
        _items.Sort((left, right) => after.IndexOf(left.Element).CompareTo(after.IndexOf(right.Element)));
        if (activeIndex < 0 && _items.Count > 0)
        {
            Activate(_items.Find(item => item.Visible == XlSheetVisibility.xlSheetVisible) ?? _items[0]);
        }

        _workbook.Saved = false;
    }
}
