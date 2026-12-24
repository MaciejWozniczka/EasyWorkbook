using DocumentFormat.OpenXml;
using EasyWorkbook.Charts;
using EasyWorkbook.Storage;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook;

/// <summary>Axes of a chart.</summary>
public sealed class ChartAxes
{
    private readonly Chart _chart;

    internal ChartAxes(Chart chart) => _chart = chart;

    /// <summary>Returns an axis.</summary>
    /// <param name="Type">Category or value axis.</param>
    /// <param name="AxisGroup">Primary or secondary axes.</param>
    /// <exception cref="InvalidOperationException">The chart has no such axis.</exception>
    public Axis this[XlAxisType Type, XlAxisGroup AxisGroup = XlAxisGroup.xlPrimary]
    {
        get
        {
            var axes = _chart.Layout.FindAxes(AxisGroup)
                ?? throw new InvalidOperationException($"The chart has no axes in the group {AxisGroup}. Add series first.");
            return new Axis(_chart.Workbook, Type == XlAxisType.xlCategory ? axes.Category : axes.Value);
        }
    }
}

/// <summary>An axis of a chart.</summary>
public sealed class Axis
{
    private static readonly EnumMap<XlTickLabelPosition, C.TickLabelPositionValues> LabelPositions = new(
        (XlTickLabelPosition.xlTickLabelPositionNextToAxis, C.TickLabelPositionValues.NextTo),
        (XlTickLabelPosition.xlTickLabelPositionHigh, C.TickLabelPositionValues.High),
        (XlTickLabelPosition.xlTickLabelPositionLow, C.TickLabelPositionValues.Low),
        (XlTickLabelPosition.xlTickLabelPositionNone, C.TickLabelPositionValues.None));

    private readonly Workbook _workbook;
    private readonly OpenXmlCompositeElement _axis;

    internal Axis(Workbook workbook, OpenXmlCompositeElement axis)
    {
        _workbook = workbook;
        _axis = axis;
    }

    /// <summary>Shows a title.</summary>
    public bool HasTitle
    {
        get => _axis.GetFirstChild<C.Title>() is not null;
        set
        {
            if (value != HasTitle)
            {
                Set(value ? ChartBuilder.CreateTitle(size: 10) : null);
            }
        }
    }

    /// <summary>The title.</summary>
    /// <exception cref="InvalidOperationException">The axis has no title. Set <see cref="HasTitle"/> first.</exception>
    public ChartTitle AxisTitle => new(
        _workbook, _axis.GetFirstChild<C.Title>() ?? throw new InvalidOperationException("The axis has no title. Set HasTitle to true first."));

    /// <summary>Lowest value, or null for an automatic one. Only for axes with numbers.</summary>
    public double? MinimumScale
    {
        get => Scaling.MinAxisValue?.Val?.Value;
        set => ChangeScale(scale => scale.MinAxisValue = value is { } number ? new C.MinAxisValue { Val = ChartBuilder.Finite(number) } : null);
    }

    /// <summary>Highest value, or null for an automatic one. Only for axes with numbers.</summary>
    public double? MaximumScale
    {
        get => Scaling.MaxAxisValue?.Val?.Value;
        set => ChangeScale(scale => scale.MaxAxisValue = value is { } number ? new C.MaxAxisValue { Val = ChartBuilder.Finite(number) } : null);
    }

    /// <summary>Distance between labels, or null for an automatic one. Only for axes with numbers.</summary>
    public double? MajorUnit
    {
        get => _axis.GetFirstChild<C.MajorUnit>()?.Val?.Value;
        set => SetUnit(value, unit => new C.MajorUnit { Val = unit });
    }

    /// <summary>Distance between minor gridlines, or null for an automatic one. Only for axes with numbers.</summary>
    public double? MinorUnit
    {
        get => _axis.GetFirstChild<C.MinorUnit>()?.Val?.Value;
        set => SetUnit(value, unit => new C.MinorUnit { Val = unit });
    }

    /// <summary>Linear or logarithmic scale. Only for axes with numbers.</summary>
    public XlScaleType ScaleType
    {
        get => Scaling.LogBase is null ? XlScaleType.xlScaleLinear : XlScaleType.xlScaleLogarithmic;
        set => ChangeScale(scale => scale.LogBase = value == XlScaleType.xlScaleLogarithmic ? new C.LogBase { Val = 10 } : null);
    }

    /// <summary>Reverses the direction of the axis.</summary>
    public bool ReversePlotOrder
    {
        get => Scaling.Orientation?.Val?.Value == C.OrientationValues.MaxMin;
        set
        {
            Scaling.Orientation = new C.Orientation { Val = value ? C.OrientationValues.MaxMin : C.OrientationValues.MinMax };
            _workbook.Saved = false;
        }
    }

    /// <summary>Shows major gridlines.</summary>
    public bool HasMajorGridlines
    {
        get => _axis.GetFirstChild<C.MajorGridlines>() is not null;
        set => Set(value ? new C.MajorGridlines(new C.ChartShapeProperties(ChartBuilder.Line(ChartBuilder.LineGray))) : null);
    }

    /// <summary>Shows minor gridlines.</summary>
    public bool HasMinorGridlines
    {
        get => _axis.GetFirstChild<C.MinorGridlines>() is not null;
        set => Set(value ? new C.MinorGridlines(new C.ChartShapeProperties(ChartBuilder.Line("F2F2F2"))) : null);
    }

    /// <summary>Position of the labels.</summary>
    public XlTickLabelPosition TickLabelPosition
    {
        get => LabelPositions.Read(_axis.GetFirstChild<C.TickLabelPosition>()?.Val?.Value);
        set => Set(new C.TickLabelPosition { Val = LabelPositions[value] });
    }

    /// <summary>The labels.</summary>
    public TickLabels TickLabels => new(_workbook, _axis);

    /// <summary>Line of the axis.</summary>
    public ChartFormat Format => ShapeProperties.FormatOf(_workbook, _axis);

    /// <summary>Shows the axis.</summary>
    public bool Visible
    {
        get => !(_axis.GetFirstChild<C.Delete>() is { } item && (item.Val?.Value ?? true));
        set => Set(new C.Delete { Val = !value });
    }

    private C.Scaling Scaling => _axis.GetOrAddChild<C.Scaling>();

    /// <summary>Hides the axis.</summary>
    public void Delete() => Visible = false;

    private void Set<T>(T? child)
        where T : OpenXmlElement
    {
        _axis.SetChild(child);
        _workbook.Saved = false;
    }

    private void SetUnit<T>(double? value, Func<double, T> create)
        where T : OpenXmlElement
    {
        RequireNumbers();
        if (value is not (null or > 0))
        {
            throw new ArgumentOutOfRangeException(nameof(value), "The distance must be positive.");
        }

        Set(value is { } number ? create(ChartBuilder.Finite(number)) : null);
    }

    private void ChangeScale(Action<C.Scaling> change)
    {
        RequireNumbers();
        change(Scaling);
        _workbook.Saved = false;
    }

    private void RequireNumbers()
    {
        if (_axis is not (C.ValueAxis or C.DateAxis))
        {
            throw new InvalidOperationException("The scale can be set only for axes with numbers.");
        }
    }
}

/// <summary>Labels of an axis.</summary>
public sealed class TickLabels
{
    private readonly Workbook _workbook;
    private readonly OpenXmlCompositeElement _axis;

    internal TickLabels(Workbook workbook, OpenXmlCompositeElement axis)
    {
        _workbook = workbook;
        _axis = axis;
    }

    /// <summary>Number format, or an empty string when it follows the cells.</summary>
    public string NumberFormat
    {
        get => _axis.GetFirstChild<C.NumberingFormat>() is { } format && format.SourceLinked?.Value != true
            ? format.FormatCode?.Value ?? string.Empty
            : string.Empty;
        set
        {
            _axis.SetChild(string.IsNullOrEmpty(value)
                ? new C.NumberingFormat { FormatCode = NumberFormats.General, SourceLinked = true }
                : new C.NumberingFormat { FormatCode = NumberFormats.QuoteText(value), SourceLinked = false });
            _workbook.Saved = false;
        }
    }

    /// <summary>Font.</summary>
    public ChartFont Font => ShapeProperties.FontOf(_workbook, _axis);
}
