using System.Drawing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Colors cells according to their values.</summary>
public sealed class ColorScale : ConditionalFormat
{
    internal ColorScale(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>Points of the scale, from the lowest; <c>ColorScaleCriteria[1]</c> is the first.</summary>
    public ConditionPoints ColorScaleCriteria
    {
        get
        {
            var scale = Rule.GetFirstChild<S.ColorScale>()!;
            var colors = scale.Elements<S.Color>().ToList();
            return new ConditionPoints(scale.Elements<S.ConditionalFormatValueObject>()
                .Select((element, index) => new ConditionPoint(Sheet.Workbook, element, colors.ElementAtOrDefault(index))));
        }
    }
}

/// <summary>Shows a bar in each cell.</summary>
public sealed class Databar : ConditionalFormat
{
    internal Databar(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>Value of the shortest bar.</summary>
    public ConditionPoint MinPoint => new(Sheet.Workbook, Bar.Elements<S.ConditionalFormatValueObject>().First(), null);

    /// <summary>Value of the longest bar.</summary>
    public ConditionPoint MaxPoint => new(Sheet.Workbook, Bar.Elements<S.ConditionalFormatValueObject>().Last(), null);

    /// <summary>Color of the bars.</summary>
    public FormatColor BarColor => new(Sheet.Workbook, Bar.GetFirstChild<S.Color>()!);

    /// <summary>Shows the values next to the bars.</summary>
    public bool ShowValue
    {
        get => Bar.ShowValue?.Value ?? true;
        set
        {
            Bar.ShowValue = value ? null : false;
            MarkChanged();
        }
    }

    private S.DataBar Bar => Rule.GetFirstChild<S.DataBar>()!;
}

/// <summary>Shows an icon in each cell.</summary>
public sealed class IconSetCondition : ConditionalFormat
{
    private static readonly EnumMap<XlIconSet, S.IconSetValues> IconSets = new(
        (XlIconSet.xl3TrafficLights1, S.IconSetValues.ThreeTrafficLights1),
        (XlIconSet.xl3TrafficLights2, S.IconSetValues.ThreeTrafficLights2),
        (XlIconSet.xl3Arrows, S.IconSetValues.ThreeArrows),
        (XlIconSet.xl3ArrowsGray, S.IconSetValues.ThreeArrowsGray),
        (XlIconSet.xl3Flags, S.IconSetValues.ThreeFlags),
        (XlIconSet.xl3Signs, S.IconSetValues.ThreeSigns),
        (XlIconSet.xl3Symbols, S.IconSetValues.ThreeSymbols),
        (XlIconSet.xl3Symbols2, S.IconSetValues.ThreeSymbols2),
        (XlIconSet.xl4Arrows, S.IconSetValues.FourArrows),
        (XlIconSet.xl4ArrowsGray, S.IconSetValues.FourArrowsGray),
        (XlIconSet.xl4RedToBlack, S.IconSetValues.FourRedToBlack),
        (XlIconSet.xl4CRV, S.IconSetValues.FourRating),
        (XlIconSet.xl4TrafficLights, S.IconSetValues.FourTrafficLights),
        (XlIconSet.xl5Arrows, S.IconSetValues.FiveArrows),
        (XlIconSet.xl5ArrowsGray, S.IconSetValues.FiveArrowsGray),
        (XlIconSet.xl5CRV, S.IconSetValues.FiveRating),
        (XlIconSet.xl5Quarters, S.IconSetValues.FiveQuarters));

    internal IconSetCondition(Worksheet sheet, S.ConditionalFormattingRule rule)
        : base(sheet, rule)
    {
    }

    /// <summary>The icons. Changing them divides the values into equal parts again.</summary>
    public XlIconSet IconSet
    {
        get => IconSets.Read(Icons.IconSetValue?.Value);
        set
        {
            var count = value.ToString()[2] - '0';
            Icons.IconSetValue = IconSets[value];
            Icons.RemoveAllChildren();
            Icons.Append(Enumerable.Range(0, count).Select(index => new S.ConditionalFormatValueObject
            {
                Type = S.ConditionalFormatValueObjectValues.Percent,
                Val = Math.Round(100.0 * index / count).ToString(System.Globalization.CultureInfo.InvariantCulture),
            }));
            MarkChanged();
        }
    }

    /// <summary>Lowest values of the icons. The first one is always 0 percent.</summary>
    public ConditionPoints IconCriteria => new(Icons.Elements<S.ConditionalFormatValueObject>()
        .Select(element => new ConditionPoint(Sheet.Workbook, element, null)));

    /// <summary>Reverses the order of the icons.</summary>
    public bool ReverseOrder
    {
        get => Icons.Reverse?.Value ?? false;
        set
        {
            Icons.Reverse = value ? true : null;
            MarkChanged();
        }
    }

    /// <summary>Hides the values.</summary>
    public bool ShowIconOnly
    {
        get => !(Icons.ShowValue?.Value ?? true);
        set
        {
            Icons.ShowValue = value ? false : null;
            MarkChanged();
        }
    }

    private S.IconSet Icons => Rule.GetFirstChild<S.IconSet>()!;
}

/// <summary>Thresholds of a color scale or icon set.</summary>
public sealed class ConditionPoints : VbaCollection<ConditionPoint>
{
    private readonly List<ConditionPoint> _points;

    internal ConditionPoints(IEnumerable<ConditionPoint> points) => _points = points.ToList();

    private protected override IReadOnlyList<ConditionPoint> Items => _points;
}

/// <summary>A threshold of a color scale, data bar or icon set.</summary>
public sealed class ConditionPoint
{
    private static readonly EnumMap<XlConditionValueTypes, S.ConditionalFormatValueObjectValues> Types = new(
        (XlConditionValueTypes.xlConditionValueNumber, S.ConditionalFormatValueObjectValues.Number),
        (XlConditionValueTypes.xlConditionValueLowestValue, S.ConditionalFormatValueObjectValues.Min),
        (XlConditionValueTypes.xlConditionValueHighestValue, S.ConditionalFormatValueObjectValues.Max),
        (XlConditionValueTypes.xlConditionValuePercent, S.ConditionalFormatValueObjectValues.Percent),
        (XlConditionValueTypes.xlConditionValueFormula, S.ConditionalFormatValueObjectValues.Formula),
        (XlConditionValueTypes.xlConditionValuePercentile, S.ConditionalFormatValueObjectValues.Percentile));

    private readonly Workbook _workbook;
    private readonly S.ConditionalFormatValueObject _element;
    private readonly S.Color? _color;

    internal ConditionPoint(Workbook workbook, S.ConditionalFormatValueObject element, S.Color? color)
    {
        _workbook = workbook;
        _element = element;
        _color = color;
    }

    /// <summary>How <see cref="Value"/> is meant.</summary>
    public XlConditionValueTypes Type
    {
        get => Types.Read(_element.Type?.Value);
        set => Modify(value, value is XlConditionValueTypes.xlConditionValueLowestValue or XlConditionValueTypes.xlConditionValueHighestValue ? null : Value ?? "0");
    }

    /// <summary>The threshold: a number, or a formula that starts with <c>=</c>. Null for the lowest and highest value.</summary>
    public object? Value
    {
        get => _element.Val?.Value is { } text ? RuleStore.FromFormula(text) : null;
        set => Modify(Type, value);
    }

    /// <summary>Color at this point of a color scale.</summary>
    /// <exception cref="InvalidOperationException">The point does not belong to a color scale.</exception>
    public FormatColor FormatColor => new(_workbook, _color ?? throw new InvalidOperationException("Only points of a color scale have colors."));

    /// <summary>Changes the kind and value together.</summary>
    /// <param name="newtype">How the value is meant.</param>
    /// <param name="newvalue">The threshold.</param>
    public void Modify(XlConditionValueTypes newtype, object? newvalue = null)
    {
        _element.Type = Types[newtype];
        _element.Val = (newvalue is null ? null : RuleStore.ToFormula(_workbook, newvalue)).ToAttribute();
        _workbook.Saved = false;
    }
}

/// <summary>A color of a color scale or data bar.</summary>
public sealed class FormatColor
{
    private readonly Workbook _workbook;
    private readonly S.Color _element;

    internal FormatColor(Workbook workbook, S.Color element)
    {
        _workbook = workbook;
        _element = element;
    }

    /// <summary>The color.</summary>
    public Color? Color
    {
        get => CellColor.Resolve(_element, _workbook.StyleRegistry.Theme);
        set => Assign(CellColor.Create<S.Color>(value ?? throw new ArgumentNullException(nameof(value))));
    }

    /// <summary>Theme color, or null when the color does not come from the theme.</summary>
    public XlThemeColor? ThemeColor
    {
        get => (XlThemeColor?)(_element.Theme?.Value + 1);
        set => Assign(CellColor.Create<S.Color>(value ?? throw new ArgumentNullException(nameof(value))));
    }

    /// <summary>Makes a theme color darker (down to -1) or lighter (up to 1).</summary>
    public double TintAndShade
    {
        get => _element.Tint?.Value ?? 0;
        set
        {
            _element.Tint = value;
            _workbook.Saved = false;
        }
    }

    private void Assign(S.Color color)
    {
        _element.ClearAllAttributes();
        _element.SetAttributes(color.GetAttributes());
        _workbook.Saved = false;
    }
}
