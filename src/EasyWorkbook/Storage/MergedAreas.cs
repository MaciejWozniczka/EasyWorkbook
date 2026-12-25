using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Merged cells of a worksheet.</summary>
internal static class MergedAreas
{
    public static IEnumerable<CellArea> In(S.Worksheet frame) =>
        (frame.GetFirstChild<S.MergeCells>()?.Elements<S.MergeCell>() ?? []).Select(AreaOf);

    public static void Add(S.Worksheet frame, CellArea area)
    {
        var container = frame.GetOrAddChild<S.MergeCells>();
        container.Append(new S.MergeCell { Reference = area.ToString() });
        container.Count = (uint)container.ChildElements.Count;
    }

    /// <summary>Splits all merged areas that touch the given one.</summary>
    public static void Remove(S.Worksheet frame, CellArea area)
    {
        if (frame.GetFirstChild<S.MergeCells>() is not { } container)
        {
            return;
        }

        foreach (var item in container.Elements<S.MergeCell>().Where(item => AreaOf(item).Intersect(area) is not null).ToList())
        {
            item.Remove();
        }

        container.Count = (uint)container.ChildElements.Count;
        if (!container.HasChildren)
        {
            container.Remove();
        }
    }

    private static CellArea AreaOf(S.MergeCell item) => A1.Parse(item.Reference!.Value!);
}
