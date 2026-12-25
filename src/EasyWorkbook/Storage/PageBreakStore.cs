using DocumentFormat.OpenXml;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Page breaks of a worksheet. Files number them by the last row or column before the break.</summary>
internal static class PageBreakStore
{
    /// <summary>Excel does not open sheets with more breaks in one direction.</summary>
    private const int MaxCount = 1026;

    public static IEnumerable<S.Break> In<T>(S.Worksheet frame)
        where T : S.PageBreakType => frame.GetFirstChild<T>()?.Elements<S.Break>() ?? [];

    /// <summary>The first row or column after the break.</summary>
    public static int PositionOf(S.Break item) => (int)(item.Id?.Value ?? 0) + 1;

    /// <summary>Adds a break, or returns the existing one.</summary>
    public static S.Break Add<T>(Worksheet sheet, Range before, int position, int lineLength)
        where T : S.PageBreakType, new()
    {
        if (before.Worksheet != sheet)
        {
            throw new ArgumentException("The range must be on this worksheet.", nameof(before));
        }

        if (position == 1)
        {
            throw new ArgumentException("A page break cannot be placed before the first row or column.", nameof(before));
        }

        var items = In<T>(sheet.Frame).ToList();
        if (items.Find(item => PositionOf(item) == position) is { } existing)
        {
            existing.ManualPageBreak = true;
            Update(sheet.Frame.GetFirstChild<T>()!);
            return existing;
        }

        if (items.Count == MaxCount)
        {
            throw new InvalidOperationException($"A worksheet can have at most {MaxCount} page breaks in one direction.");
        }

        var added = new S.Break { Id = (uint)position - 1, Max = (uint)lineLength - 1, ManualPageBreak = true };
        var container = sheet.Frame.GetOrAddChild<T>();
        if (items.Find(item => PositionOf(item) > position) is { } next)
        {
            next.InsertBeforeSelf(added);
        }
        else
        {
            container.AppendChild(added);
        }

        Update(container);
        sheet.Workbook.Saved = false;
        return added;
    }

    public static void Delete(Worksheet sheet, S.Break item)
    {
        if (item.Parent is S.PageBreakType container)
        {
            item.Remove();
            Update(container);
            sheet.Workbook.Saved = false;
        }
    }

    /// <summary>Moves breaks together with entire rows or columns.</summary>
    public static void Apply(S.Worksheet frame, StructuralEdit edit)
    {
        S.PageBreakType? container = edit.AlongRows ? frame.GetFirstChild<S.RowBreaks>() : frame.GetFirstChild<S.ColumnBreaks>();
        if (container is null)
        {
            return;
        }

        foreach (var item in container.Elements<S.Break>().ToList())
        {
            if (edit.Apply(PositionOf(item), PositionOf(item)) is { Low: > 1 } moved)
            {
                item.Id = (uint)moved.Low - 1;
            }
            else
            {
                item.Remove();
            }
        }

        Update(container);
    }

    private static void Update(S.PageBreakType container)
    {
        if (!container.HasChildren)
        {
            container.Remove();
            return;
        }

        container.Count = (uint)container.ChildElements.Count;
        container.ManualBreakCount = (uint)container.Elements<S.Break>().Count(item => item.ManualPageBreak?.Value == true);
    }
}
