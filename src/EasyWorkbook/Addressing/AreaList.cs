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

    /// <summary>Divides areas so that each cell belongs to one of them only.</summary>
    public static List<CellArea> WithoutOverlaps(IEnumerable<CellArea> areas) => areas.Aggregate(new List<CellArea>(), (result, area) =>
    {
        result.AddRange(Subtract([area], result.Where(item => item.Intersect(area) is not null).ToList()));
        return result;
    });

    /// <summary>Joins areas of equal width that follow one another. They must be given from top to bottom.</summary>
    public static CellArea[] Join(IEnumerable<CellArea> areas)
    {
        var joined = new List<CellArea>();
        var last = new Dictionary<(int, int), int>();
        foreach (var area in areas)
        {
            if (last.TryGetValue((area.Left, area.Right), out var index) && joined[index].Bottom + 1 == area.Top)
            {
                joined[index] = joined[index] with { Bottom = area.Bottom };
                continue;
            }

            last[(area.Left, area.Right)] = joined.Count;
            joined.Add(area);
        }

        return [.. joined];
    }

    /// <summary>Joins entire rows, or entire columns, that overlap, so that none is counted or deleted twice.</summary>
    public static CellArea[] JoinLines(CellArea[] lines, bool areRows)
    {
        var joined = new List<CellArea>();
        foreach (var line in areRows ? lines.OrderBy(line => line.Top) : lines.OrderBy(line => line.Left))
        {
            if (joined.Count > 0 && joined[^1].Intersect(line) is not null)
            {
                joined[^1] = joined[^1].Union(line);
            }
            else
            {
                joined.Add(line);
            }
        }

        return joined.Count == lines.Length ? lines : [.. joined];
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
