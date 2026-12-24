using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook;

/// <summary>Groups of series of the same type.</summary>
public sealed class ChartGroups : VbaCollection<ChartGroup>
{
    private readonly Chart _chart;

    internal ChartGroups(Chart chart) => _chart = chart;

    private protected override IReadOnlyList<ChartGroup> Items =>
        _chart.Layout.Groups.Select(group => new ChartGroup(_chart.Workbook, group)).ToList();
}

/// <summary>Settings shared by series of the same type.</summary>
public sealed class ChartGroup
{
    private readonly Workbook _workbook;
    private readonly OpenXmlCompositeElement _group;

    internal ChartGroup(Workbook workbook, OpenXmlCompositeElement group)
    {
        _workbook = workbook;
        _group = group;
    }

    /// <summary>Space between columns or bars in percent of their width, from 0 to 500.</summary>
    public int GapWidth
    {
        get => _group.GetFirstChild<C.GapWidth>()?.Val?.Value ?? 150;
        set => Set(new C.GapWidth { Val = (ushort)InRange(value, 0, 500) });
    }

    /// <summary>How much columns or bars overlap, from -100 to 100.</summary>
    public int Overlap
    {
        get => _group.GetFirstChild<C.Overlap>()?.Val?.Value ?? 0;
        set => Set(new C.Overlap { Val = (sbyte)InRange(value, -100, 100) });
    }

    /// <summary>Gives each point of a single series its own color.</summary>
    public bool VaryByCategories
    {
        get => _group.GetFirstChild<C.VaryColors>() is { } item && (item.Val?.Value ?? true);
        set => Set(new C.VaryColors { Val = value });
    }

    /// <summary>Size of the hole of a doughnut chart in percent, from 10 to 90.</summary>
    public int DoughnutHoleSize
    {
        get => _group.GetFirstChild<C.HoleSize>()?.Val?.Value ?? 10;
        set => Set(new C.HoleSize { Val = (byte)InRange(value, 10, 90) });
    }

    /// <summary>Angle of the first slice of a pie or doughnut chart, from 0 to 360 degrees.</summary>
    public int FirstSliceAngle
    {
        get => _group.GetFirstChild<C.FirstSliceAngle>()?.Val?.Value ?? 0;
        set => Set(new C.FirstSliceAngle { Val = (ushort)InRange(value, 0, 360) });
    }

    private static int InRange(int value, int low, int high) => value >= low && value <= high
        ? value
        : throw new ArgumentOutOfRangeException(nameof(value), $"The value must be from {low} to {high}.");

    private void Set<T>(T child)
        where T : OpenXmlElement
    {
        _group.RemoveAllChildren<T>();
        if (!_group.AddChild(child, throwOnError: false))
        {
            throw new InvalidOperationException($"This setting is not available for this type of chart.");
        }

        _workbook.Saved = false;
    }
}
