using EasyWorkbook.Charts;
using EasyWorkbook.Storage;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook;

/// <summary>Labels of the points of a series.</summary>
public sealed class DataLabels
{
    internal static readonly EnumMap<XlDataLabelPosition, C.DataLabelPositionValues> Positions = new(
        (XlDataLabelPosition.xlLabelPositionBestFit, C.DataLabelPositionValues.BestFit),
        (XlDataLabelPosition.xlLabelPositionAbove, C.DataLabelPositionValues.Top),
        (XlDataLabelPosition.xlLabelPositionBelow, C.DataLabelPositionValues.Bottom),
        (XlDataLabelPosition.xlLabelPositionOutsideEnd, C.DataLabelPositionValues.OutsideEnd),
        (XlDataLabelPosition.xlLabelPositionInsideEnd, C.DataLabelPositionValues.InsideEnd),
        (XlDataLabelPosition.xlLabelPositionInsideBase, C.DataLabelPositionValues.InsideBase),
        (XlDataLabelPosition.xlLabelPositionCenter, C.DataLabelPositionValues.Center),
        (XlDataLabelPosition.xlLabelPositionLeft, C.DataLabelPositionValues.Left),
        (XlDataLabelPosition.xlLabelPositionRight, C.DataLabelPositionValues.Right));

    private readonly Series _series;

    internal DataLabels(Series series) => _series = series;

    /// <summary>Shows values.</summary>
    public bool ShowValue
    {
        get => IsShown<C.ShowValue>();
        set => Change(labels => labels.SetChild(new C.ShowValue { Val = value }));
    }

    /// <summary>Shows names of categories.</summary>
    public bool ShowCategoryName
    {
        get => IsShown<C.ShowCategoryName>();
        set => Change(labels => labels.SetChild(new C.ShowCategoryName { Val = value }));
    }

    /// <summary>Shows the name of the series.</summary>
    public bool ShowSeriesName
    {
        get => IsShown<C.ShowSeriesName>();
        set => Change(labels => labels.SetChild(new C.ShowSeriesName { Val = value }));
    }

    /// <summary>Shows percentages in pie and doughnut charts.</summary>
    public bool ShowPercentage
    {
        get => IsShown<C.ShowPercent>();
        set => Change(labels => labels.SetChild(new C.ShowPercent { Val = value }));
    }

    /// <summary>Shows sizes of bubbles.</summary>
    public bool ShowBubbleSize
    {
        get => IsShown<C.ShowBubbleSize>();
        set => Change(labels => labels.SetChild(new C.ShowBubbleSize { Val = value }));
    }

    /// <summary>Text between parts of a label.</summary>
    public string Separator
    {
        get => Element.GetFirstChild<C.Separator>()?.Text ?? ", ";
        set => Change(labels => labels.SetChild(new C.Separator(value)));
    }

    /// <summary>Position, or null for the default one.</summary>
    /// <exception cref="ArgumentException">This type of chart does not allow the position.</exception>
    public XlDataLabelPosition? Position
    {
        get => Element.GetFirstChild<C.DataLabelPosition>()?.Val?.Value is { } value ? Positions.Read(value) : null;
        set
        {
            if (value is { } position && _series.Kind?.LabelPositions.Contains(position) != true)
            {
                throw new ArgumentException($"{position} is not available for this type of chart.");
            }

            Change(labels => labels.SetChild(value is null ? null : new C.DataLabelPosition { Val = Positions[value.Value] }));
        }
    }

    /// <summary>Number format, or an empty string when it follows the cells.</summary>
    public string NumberFormat
    {
        get => Element.GetFirstChild<C.NumberingFormat>() is { } format && format.SourceLinked?.Value != true
            ? format.FormatCode?.Value ?? string.Empty
            : string.Empty;
        set => Change(labels => labels.SetChild(string.IsNullOrEmpty(value)
            ? null
            : new C.NumberingFormat { FormatCode = NumberFormats.QuoteText(value), SourceLinked = false }));
    }

    /// <summary>Font.</summary>
    public ChartFont Font => ShapeProperties.FontOf(_series.Workbook, Element);

    /// <summary>Fill and border.</summary>
    public ChartFormat Format => ShapeProperties.FormatOf(_series.Workbook, Element);

    private C.DataLabels Element => _series.Element.GetFirstChild<C.DataLabels>() ?? throw new InvalidOperationException("The labels were deleted.");

    /// <summary>Removes the labels.</summary>
    public void Delete() => _series.HasDataLabels = false;

    /// <summary>Creates labels with values. Files must tell about every part whether it is shown.</summary>
    internal static C.DataLabels Create() => new(
        new C.ShowLegendKey { Val = false },
        new C.ShowValue { Val = true },
        new C.ShowCategoryName { Val = false },
        new C.ShowSeriesName { Val = false },
        new C.ShowPercent { Val = false },
        new C.ShowBubbleSize { Val = false });

    private bool IsShown<T>()
        where T : C.BooleanType => Element.GetFirstChild<T>() is { } item && (item.Val?.Value ?? true);

    private void Change(Action<C.DataLabels> change)
    {
        change(Element);
        _series.Workbook.Saved = false;
    }
}

/// <summary>Trendlines of a series.</summary>
public sealed class Trendlines : VbaCollection<Trendline>
{
    private readonly Series _series;

    internal Trendlines(Series series) => _series = series;

    private protected override IReadOnlyList<Trendline> Items =>
        _series.Element.Elements<C.Trendline>().Select(element => new Trendline(_series.Workbook, element)).ToList();

    /// <summary>Adds a trendline.</summary>
    /// <param name="Type">Type.</param>
    /// <param name="Order">Order of a polynomial, from 2 to 6.</param>
    /// <param name="Period">Number of points of a moving average, from 2.</param>
    /// <param name="Forward">Number of periods to extend the line forward.</param>
    /// <param name="Backward">Number of periods to extend the line backward.</param>
    /// <param name="Intercept">Value at which the line crosses the axis.</param>
    /// <param name="DisplayEquation">Shows the equation.</param>
    /// <param name="DisplayRSquared">Shows the R-squared value.</param>
    /// <param name="Name">Name in the legend; Excel makes one when omitted.</param>
    public Trendline Add(
        XlTrendlineType Type = XlTrendlineType.xlLinear,
        int Order = 2,
        int Period = 2,
        double? Forward = null,
        double? Backward = null,
        double? Intercept = null,
        bool DisplayEquation = false,
        bool DisplayRSquared = false,
        string? Name = null)
    {
        _series.Require(kind => kind.CanHaveTrendlines, "A trendline");
        if (Type == XlTrendlineType.xlPolynomial && Order is < 2 or > 6)
        {
            throw new ArgumentOutOfRangeException(nameof(Order), "Order must be from 2 to 6.");
        }

        if (Type == XlTrendlineType.xlMovingAvg && Period is < 2 or > 255)
        {
            throw new ArgumentOutOfRangeException(nameof(Period), "Period must be from 2 to 255.");
        }

        var element = new C.Trendline
        {
            TrendlineName = Name is null ? null : new C.TrendlineName(Name),
            TrendlineType = new C.TrendlineType { Val = Trendline.Types[Type] },
            PolynomialOrder = Type == XlTrendlineType.xlPolynomial ? new C.PolynomialOrder { Val = (byte)Order } : null,
            Period = Type == XlTrendlineType.xlMovingAvg ? new C.Period { Val = (uint)Period } : null,
            Forward = Forward is { } forward ? new C.Forward { Val = ChartBuilder.Finite(forward) } : null,
            Backward = Backward is { } backward ? new C.Backward { Val = ChartBuilder.Finite(backward) } : null,
            Intercept = Intercept is { } intercept ? new C.Intercept { Val = ChartBuilder.Finite(intercept) } : null,
            DisplayRSquaredValue = new C.DisplayRSquaredValue { Val = DisplayRSquared },
            DisplayEquation = new C.DisplayEquation { Val = DisplayEquation },
        };
        _series.Element.AddNext(element);
        _series.Workbook.Saved = false;
        return new Trendline(_series.Workbook, element);
    }
}

/// <summary>A trendline.</summary>
public sealed class Trendline
{
    internal static readonly EnumMap<XlTrendlineType, C.TrendlineValues> Types = new(
        (XlTrendlineType.xlLinear, C.TrendlineValues.Linear),
        (XlTrendlineType.xlExponential, C.TrendlineValues.Exponential),
        (XlTrendlineType.xlLogarithmic, C.TrendlineValues.Logarithmic),
        (XlTrendlineType.xlMovingAvg, C.TrendlineValues.MovingAverage),
        (XlTrendlineType.xlPolynomial, C.TrendlineValues.Polynomial),
        (XlTrendlineType.xlPower, C.TrendlineValues.Power));

    private readonly Workbook _workbook;
    private readonly C.Trendline _element;

    internal Trendline(Workbook workbook, C.Trendline element)
    {
        _workbook = workbook;
        _element = element;
    }

    /// <summary>Type.</summary>
    public XlTrendlineType Type => Types.Read(_element.TrendlineType?.Val?.Value);

    /// <summary>Name in the legend, or an empty string when Excel makes one.</summary>
    public string Name => _element.TrendlineName?.Text ?? string.Empty;

    /// <summary>Shows the equation.</summary>
    public bool DisplayEquation
    {
        get => _element.DisplayEquation is { } item && (item.Val?.Value ?? true);
        set
        {
            _element.DisplayEquation = new C.DisplayEquation { Val = value };
            _workbook.Saved = false;
        }
    }

    /// <summary>Shows the R-squared value.</summary>
    public bool DisplayRSquared
    {
        get => _element.DisplayRSquaredValue is { } item && (item.Val?.Value ?? true);
        set
        {
            _element.DisplayRSquaredValue = new C.DisplayRSquaredValue { Val = value };
            _workbook.Saved = false;
        }
    }

    /// <summary>Line.</summary>
    public ChartFormat Format => ShapeProperties.FormatOf(_workbook, _element);

    /// <summary>Removes the trendline.</summary>
    public void Delete()
    {
        _element.Remove();
        _workbook.Saved = false;
    }
}

/// <summary>Points of a series, which can have their own look.</summary>
public sealed class Points
{
    private readonly Series _series;

    internal Points(Series series) => _series = series;

    /// <summary>Returns a point by its position, counting from 1.</summary>
    /// <param name="index">Position of the point.</param>
    public Point this[int index]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
            return new Point(_series, (uint)index - 1);
        }
    }
}

/// <summary>A point of a series: a column, a slice or a marker.</summary>
public sealed class Point
{
    private readonly Series _series;
    private readonly uint _index;

    internal Point(Series series, uint index)
    {
        _series = series;
        _index = index;
    }

    /// <summary>Fill and line of this point only.</summary>
    public ChartFormat Format => new(_series.Workbook, isNeeded => isNeeded
        ? GetOrAdd().GetOrAddChild<C.ChartShapeProperties>()
        : Find()?.GetFirstChild<C.ChartShapeProperties>());

    /// <summary>Distance of a pie slice from the center, from 0 to 400 percent.</summary>
    public int Explosion
    {
        get => (int)(Find()?.GetFirstChild<C.Explosion>()?.Val?.Value ?? 0);
        set
        {
            _series.Require(kind => !kind.HasAxes, nameof(Explosion));
            if (value is < 0 or > 400)
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Explosion must be from 0 to 400.");
            }

            GetOrAdd().SetChild(new C.Explosion { Val = (uint)value });
            _series.Workbook.Saved = false;
        }
    }

    private C.DataPoint? Find() => _series.Element.Elements<C.DataPoint>().FirstOrDefault(item => item.Index?.Val?.Value == _index);

    private C.DataPoint GetOrAdd()
    {
        if (Find() is { } existing)
        {
            return existing;
        }

        var point = new C.DataPoint(new C.Index { Val = _index });
        if (_series.Element.Elements<C.DataPoint>().LastOrDefault(item => item.Index?.Val?.Value < _index) is { } previous)
        {
            previous.InsertAfterSelf(point);
        }
        else if (_series.Element.GetFirstChild<C.DataPoint>() is { } first)
        {
            first.InsertBeforeSelf(point);
        }
        else
        {
            _series.Element.AddChild(point);
        }

        return point;
    }
}
