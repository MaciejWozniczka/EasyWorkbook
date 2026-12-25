namespace EasyWorkbook.Addressing;

/// <summary>Space separated lists of areas, used by rules that apply to several blocks of cells.</summary>
internal static class AreaList
{
    public static List<CellArea> Parse(string? text) =>
        (text ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(A1.Parse).ToList();

    public static string Format(IEnumerable<CellArea> areas) => string.Join(' ', areas);

    public static bool Overlap(IEnumerable<CellArea> areas, IReadOnlyCollection<CellArea> others) =>
        areas.Any(area => others.Any(other => other.Intersect(area) is not null));

    /// <summary>Adds an area, joining it with one that it extends downwards.</summary>
    public static void Add(List<CellArea> areas, CellArea added)
    {
        var index = areas.FindIndex(area => area.Left == added.Left && area.Right == added.Right && area.Bottom + 1 == added.Top);
        if (index < 0)
        {
            areas.Add(added);
        }
        else
        {
            areas[index] = areas[index] with { Bottom = added.Bottom };
        }
    }

    /// <summary>Returns the parts of the areas that lie outside of the removed ones.</summary>
    public static List<CellArea> Subtract(IEnumerable<CellArea> areas, IEnumerable<CellArea> removed) =>
        removed.Aggregate(areas.ToList(), (rest, hole) => rest.SelectMany(area => Subtract(area, hole)).ToList());

    private static IEnumerable<CellArea> Subtract(CellArea area, CellArea hole)
    {
        if (area.Intersect(hole) is not { } common)
        {
            yield return area;
            yield break;
        }

        if (common.Top > area.Top)
        {
            yield return area with { Bottom = common.Top - 1 };
        }

        if (common.Left > area.Left)
        {
            yield return common with { Left = area.Left, Right = common.Left - 1 };
        }

        if (common.Right < area.Right)
        {
            yield return common with { Left = common.Right + 1, Right = area.Right };
        }

        if (common.Bottom < area.Bottom)
        {
            yield return area with { Top = common.Bottom + 1 };
        }
    }
}
