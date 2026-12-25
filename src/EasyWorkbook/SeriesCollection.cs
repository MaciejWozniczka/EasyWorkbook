using System.Collections;
using System.Globalization;
using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Charts;
using EasyWorkbook.Storage;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook;

/// <summary>Series of a chart in the order in which they are plotted.</summary>
public sealed class SeriesCollection : VbaNamedCollection<Series>
{
    private readonly Chart _chart;

    internal SeriesCollection(Chart chart) => _chart = chart;

    private protected override IReadOnlyList<Series> Items =>
        _chart.Layout.Series.Select(element => new Series(_chart, SeriesLayout.IndexOf(element))).ToList();

    /// <summary>Adds an empty series of the same type as the last one. Set its Values and Name.</summary>
    public Series NewSeries()
    {
        var layout = _chart.Layout;
        var last = layout.Series.LastOrDefault();
        var kind = last is null
            ? _chart.DefaultKind
            : SeriesLayout.KindOf(last) ?? throw new InvalidOperationException("Series cannot be added to a chart of this type.");
        var element = layout.AddSeries(kind, last is null || !kind.HasAxes ? XlAxisGroup.xlPrimary : layout.AxisGroupOf(last.Parent!));
        _chart.Workbook.Saved = false;
        return new Series(_chart, SeriesLayout.IndexOf(element));
    }

    private protected override string NameOf(Series item) => item.Name;
}

/// <summary>A series of a chart.</summary>
public sealed class Series
{
    private static readonly EnumMap<XlMarkerStyle, C.MarkerStyleValues> MarkerStyles = new(
        (XlMarkerStyle.xlMarkerStyleAutomatic, C.MarkerStyleValues.Auto),
        (XlMarkerStyle.xlMarkerStyleNone, C.MarkerStyleValues.None),
        (XlMarkerStyle.xlMarkerStyleSquare, C.MarkerStyleValues.Square),
        (XlMarkerStyle.xlMarkerStyleDiamond, C.MarkerStyleValues.Diamond),
        (XlMarkerStyle.xlMarkerStyleTriangle, C.MarkerStyleValues.Triangle),
        (XlMarkerStyle.xlMarkerStyleStar, C.MarkerStyleValues.Star),
        (XlMarkerStyle.xlMarkerStyleCircle, C.MarkerStyleValues.Circle),
        (XlMarkerStyle.xlMarkerStylePlus, C.MarkerStyleValues.Plus),
        (XlMarkerStyle.xlMarkerStyleX, C.MarkerStyleValues.X),
        (XlMarkerStyle.xlMarkerStyleDash, C.MarkerStyleValues.Dash),
        (XlMarkerStyle.xlMarkerStyleDot, C.MarkerStyleValues.Dot));

    private readonly Chart _chart;
    private readonly uint _index;

    internal Series(Chart chart, uint index)
    {
        _chart = chart;
        _index = index;
    }

    /// <summary>
    /// Name shown in the legend. Assign text, or a formula such as <c>"=Data!$B$1"</c> to take the name from a cell.
    /// </summary>
    public string Name
    {
        get
        {
            var text = Element.GetFirstChild<C.SeriesText>();
            return text?.StringReference?.Formula?.Text is { } formula
                ? RangeAddress.FromFormula(Workbook, formula)?.Text ?? "=" + formula
                : text?.GetFirstChild<C.NumericValue>()?.Text ?? string.Empty;
        }

        set
        {
            Element.SetChild(string.IsNullOrEmpty(value) ? null
                : value[0] == '=' ? new C.SeriesText(new C.StringReference(new C.Formula(value[1..])))
                : new C.SeriesText(new C.NumericValue(value)));
            Workbook.Saved = false;
        }
    }

    /// <summary>
    /// Values. Assign a <see cref="Range"/>, a formula such as <c>"=Data!$B$2:$B$9"</c> or an array of numbers. Reading
    /// returns the range, or an array when the values are not in cells.
    /// </summary>
    public object? Values
    {
        get => Read(Kind?.UsesNumericX == true ? Element.GetFirstChild<C.YValues>() : Element.GetFirstChild<C.Values>());
        set
        {
            if (UsesNumericX)
            {
                SetData<C.YValues>(value, isNumeric: true);
            }
            else
            {
                SetData<C.Values>(value, isNumeric: true);
            }
        }
    }

    /// <summary>Categories, or X values of a scatter or bubble chart. They are assigned in the same ways as <see cref="Values"/>.</summary>
    public object? XValues
    {
        get => Read(Kind?.UsesNumericX == true ? Element.GetFirstChild<C.XValues>() : Element.GetFirstChild<C.CategoryAxisData>());
        set
        {
            if (UsesNumericX)
            {
                SetData<C.XValues>(value, isNumeric: true);
            }
            else
            {
                SetData<C.CategoryAxisData>(value, isNumeric: false);
            }
        }
    }

    /// <summary>Sizes of bubbles, assigned in the same ways as <see cref="Values"/>.</summary>
    public object? BubbleSizes
    {
        get => Read(Element.GetFirstChild<C.BubbleSize>());
        set
        {
            Require(kind => kind.Family == ChartFamily.Bubble, nameof(BubbleSizes));
            SetData<C.BubbleSize>(value, isNumeric: true);
        }
    }

    /// <summary>
    /// Type of this series, which can differ from the others in a combination chart. Null when the type is not supported.
    /// </summary>
    public XlChartType? ChartType
    {
        get => Kind?.Type;
        set => Convert(ChartKind.Of(value ?? throw new ArgumentNullException(nameof(value))), AxisGroup);
    }

    /// <summary>Primary or secondary axes.</summary>
    public XlAxisGroup AxisGroup
    {
        get => _chart.Layout.AxisGroupOf(Element.Parent!);
        set
        {
            if (value != AxisGroup)
            {
                Convert(Kind is { HasAxes: true } kind ? kind : throw new InvalidOperationException("This type of chart has no axes."), value);
            }
        }
    }

    /// <summary>Fill and line. For line and scatter charts, the line is the series itself.</summary>
    public ChartFormat Format => new(Workbook, isNeeded => isNeeded
        ? Element.GetOrAddChild<C.ChartShapeProperties>()
        : Element.GetFirstChild<C.ChartShapeProperties>());

    /// <summary>Style of markers in line, scatter and radar charts.</summary>
    public XlMarkerStyle MarkerStyle
    {
        get => MarkerStyles.Read(Element.GetFirstChild<C.Marker>()?.Symbol?.Val?.Value);
        set => ChangeMarker(marker => marker.Symbol = value == XlMarkerStyle.xlMarkerStyleAutomatic ? null : new C.Symbol { Val = MarkerStyles[value] });
    }

    /// <summary>Size of markers, from 2 to 72 points.</summary>
    public int MarkerSize
    {
        get => Element.GetFirstChild<C.Marker>()?.Size?.Val?.Value ?? 5;
        set
        {
            if (value is < 2 or > 72)
            {
                throw new ArgumentOutOfRangeException(nameof(value), "MarkerSize must be from 2 to 72.");
            }

            ChangeMarker(marker => marker.Size = new C.Size { Val = (byte)value });
        }
    }

    /// <summary>Draws a smooth line in line and scatter charts.</summary>
    public bool Smooth
    {
        get => Element.GetFirstChild<C.Smooth>() is { } smooth && (smooth.Val?.Value ?? true);
        set
        {
            Require(kind => kind.Family is ChartFamily.Line or ChartFamily.Scatter, nameof(Smooth));
            Element.SetChild(new C.Smooth { Val = value });
            Workbook.Saved = false;
        }
    }

    /// <summary>Distance of pie slices from the center, from 0 to 400 percent.</summary>
    public int Explosion
    {
        get => (int)(Element.GetFirstChild<C.Explosion>()?.Val?.Value ?? 0);
        set
        {
            Require(kind => !kind.HasAxes, nameof(Explosion));
            if (value is < 0 or > 400)
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Explosion must be from 0 to 400.");
            }

            Element.SetChild(value == 0 ? null : new C.Explosion { Val = (uint)value });
            Workbook.Saved = false;
        }
    }

    /// <summary>Shows labels with values.</summary>
    public bool HasDataLabels
    {
        get => Element.GetFirstChild<C.DataLabels>() is { } labels && labels.GetFirstChild<C.Delete>() is null;
        set
        {
            if (value != HasDataLabels)
            {
                Element.SetChild(value ? DataLabels.Create() : null);
                Workbook.Saved = false;
            }
        }
    }

    /// <summary>Labels of the points. Using them turns them on.</summary>
    public DataLabels DataLabels
    {
        get
        {
            HasDataLabels = true;
            return new DataLabels(this);
        }
    }

    /// <summary>Trendlines.</summary>
    public Trendlines Trendlines => new(this);

    /// <summary>Single points: <c>Points[2].Format.Fill.ForeColor.RGB</c>.</summary>
    public Points Points => new(this);

    internal Workbook Workbook => _chart.Workbook;

    internal ChartKind? Kind => SeriesLayout.KindOf(Element);

    /// <summary>The element is replaced when the type of the series changes, so it is always looked up.</summary>
    internal OpenXmlCompositeElement Element => _chart.Layout.Series.FirstOrDefault(item => SeriesLayout.IndexOf(item) == _index)
        ?? throw new InvalidOperationException("The series was deleted.");

    private bool UsesNumericX => Kind?.UsesNumericX ?? false;

    /// <summary>Removes the series.</summary>
    public void Delete()
    {
        _chart.Layout.Remove(Element);
        Workbook.Saved = false;
    }

    internal ChartKind Require(Func<ChartKind, bool> isAllowed, string feature) => Kind is { } kind && isAllowed(kind)
        ? kind
        : throw new InvalidOperationException($"{feature} is not available for this type of chart.");

    private static OpenXmlElement Literal(Array values, bool isNumeric)
    {
        var points = values.Cast<object?>().ToList();
        if (isNumeric || points.TrueForAll(value => value is not (string or null)))
        {
            var numbers = new C.NumberLiteral(new C.FormatCode(NumberFormats.General), new C.PointCount { Val = (uint)points.Count });
            numbers.Append(points.Select((value, index) => new C.NumericPoint(
                new C.NumericValue(ChartBuilder.Finite(System.Convert.ToDouble(value, CultureInfo.InvariantCulture)).ToString("R", CultureInfo.InvariantCulture))) { Index = (uint)index }));
            return numbers;
        }

        var strings = new C.StringLiteral(new C.PointCount { Val = (uint)points.Count });
        strings.Append(points.Select((value, index) => new C.StringPoint(
            new C.NumericValue(System.Convert.ToString(value, CultureInfo.CurrentCulture) ?? string.Empty)) { Index = (uint)index }));
        return strings;
    }

    private OpenXmlElement Reference(string formula, bool isNumeric)
    {
        var range = RangeAddress.FromFormula(Workbook, formula);
        if (!isNumeric && range is { CellAreas.Length: 1 } && range.FirstArea is { RowCount: > 1, ColumnCount: > 1 })
        {
            return new C.MultiLevelStringReference(new C.Formula(formula));
        }

        var isText = !isNumeric && (range is null
            || range.CellAreas.SelectMany(range.Worksheet.Data.CellsIn).Any(item => item.Cell.PlainValue is string || item.Cell is { Formula: not null, Value: null }));
        return isText ? new C.StringReference(new C.Formula(formula)) : new C.NumberReference(new C.Formula(formula));
    }

    private object? Read(OpenXmlCompositeElement? data) => data?.FirstChild switch
    {
        null => null,
        C.NumberLiteral literal => literal.Elements<C.NumericPoint>()
            .Select(point => (object)double.Parse(point.NumericValue!.Text, NumberStyles.Float, CultureInfo.InvariantCulture)).ToArray(),
        C.StringLiteral literal => literal.Elements<C.StringPoint>().Select(point => (object)point.NumericValue!.Text).ToArray(),
        var reference => reference.GetFirstChild<C.Formula>()?.Text is { } formula
            ? RangeAddress.FromFormula(Workbook, formula) ?? (object)("=" + formula)
            : null,
    };

    private void SetData<T>(object? value, bool isNumeric)
        where T : OpenXmlCompositeElement, new()
    {
        var container = new T();
        switch (value)
        {
            case null:
                break;
            case Range range:
                container.Append(Reference(range.QualifiedAddress, isNumeric));
                break;
            case string { Length: > 1 } formula when formula[0] == '=':
                container.Append(Reference(formula[1..], isNumeric));
                break;
            case IEnumerable items and not string:
                container.Append(Literal(items.Cast<object?>().ToArray(), isNumeric));
                break;
            default:
                throw new ArgumentException("Assign a Range, a formula that starts with \"=\" or an array.");
        }

        Element.SetChild(container.HasChildren ? container : null);
        Workbook.Saved = false;
    }

    private void ChangeMarker(Action<C.Marker> change)
    {
        Require(kind => kind.Family is ChartFamily.Line or ChartFamily.Scatter or ChartFamily.Radar && !kind.IsFilled, "Markers");
        change(Element.GetOrAddChild<C.Marker>());
        Workbook.Saved = false;
    }

    private void Convert(ChartKind kind, XlAxisGroup axisGroup)
    {
        _chart.Layout.Convert(Element, kind, axisGroup);
        Workbook.Saved = false;
    }
}
