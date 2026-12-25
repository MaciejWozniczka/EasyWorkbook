using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Pivots;

/// <summary>A field used as values.</summary>
internal sealed class PivotDataField(PivotTable table, S.DataField element) : PivotField(table)
{
    private static readonly EnumMap<XlConsolidationFunction, S.DataConsolidateFunctionValues> Functions = new(
        (XlConsolidationFunction.xlSum, S.DataConsolidateFunctionValues.Sum),
        (XlConsolidationFunction.xlCount, S.DataConsolidateFunctionValues.Count),
        (XlConsolidationFunction.xlAverage, S.DataConsolidateFunctionValues.Average),
        (XlConsolidationFunction.xlMax, S.DataConsolidateFunctionValues.Maximum),
        (XlConsolidationFunction.xlMin, S.DataConsolidateFunctionValues.Minimum),
        (XlConsolidationFunction.xlProduct, S.DataConsolidateFunctionValues.Product),
        (XlConsolidationFunction.xlCountNums, S.DataConsolidateFunctionValues.CountNumbers),
        (XlConsolidationFunction.xlStDev, S.DataConsolidateFunctionValues.StandardDeviation),
        (XlConsolidationFunction.xlStDevP, S.DataConsolidateFunctionValues.StandardDeviationP),
        (XlConsolidationFunction.xlVar, S.DataConsolidateFunctionValues.Variance),
        (XlConsolidationFunction.xlVarP, S.DataConsolidateFunctionValues.VarianceP));

    private static readonly EnumMap<XlPivotFieldCalculation, S.ShowDataAsValues> Calculations = new(
        (XlPivotFieldCalculation.xlNoAdditionalCalculation, S.ShowDataAsValues.Normal),
        (XlPivotFieldCalculation.xlPercentOfRow, S.ShowDataAsValues.PercentOfRaw),
        (XlPivotFieldCalculation.xlPercentOfColumn, S.ShowDataAsValues.PercentOfColumn),
        (XlPivotFieldCalculation.xlPercentOfTotal, S.ShowDataAsValues.PercentOfTotal),
        (XlPivotFieldCalculation.xlIndex, S.ShowDataAsValues.Index));

    public override string Name => element.Name?.Value ?? SourceName;

    public override string SourceName => Table.PivotCache.Fields[(int)element.Field!.Value].Name!.Value!;

    public override string Caption
    {
        get => Name;
        set
        {
            if (!string.Equals(value, Name, StringComparison.OrdinalIgnoreCase))
            {
                Table.RequireFreeFieldName(value);
            }

            element.Name = value;
            Table.MarkChanged();
        }
    }

    public override XlPivotFieldOrientation Orientation
    {
        get => element.Parent is null ? XlPivotFieldOrientation.xlHidden : XlPivotFieldOrientation.xlDataField;
        set
        {
            if (value == Orientation)
            {
                return;
            }

            if (value != XlPivotFieldOrientation.xlHidden)
            {
                throw new InvalidOperationException($"'{Name}' can only stay in values or be hidden. Move the field '{SourceName}' instead.");
            }

            Table.RemoveDataField(element);
        }
    }

    public override int Position
    {
        get => Siblings.TakeWhile(item => item != element).Count() + 1;
        set
        {
            CheckPosition(value, Siblings.Count);
            var container = element.Parent!;
            element.Remove();
            container.InsertAt(element, value - 1);
            Table.ForgetReferences(PivotLayout.ValuesField);
            Table.MarkChanged();
        }
    }

    public override XlConsolidationFunction Function
    {
        get => Functions.Read(element.Subtotal?.Value);
        set
        {
            // An automatic name follows the calculation, as in Excel.
            var isAutomatic = Name == $"{LabelOf(Function)} of {SourceName}";
            element.Subtotal = ToAttribute(value);
            var name = $"{LabelOf(value)} of {SourceName}";
            if (isAutomatic && Table.PivotFields.Find(name) is null)
            {
                element.Name = name;
            }

            Table.MarkChanged();
        }
    }

    public override string NumberFormat
    {
        get => Table.Worksheet.Workbook.StyleRegistry.CodeOf(element.NumberFormatId?.Value ?? 0);
        set
        {
            ArgumentException.ThrowIfNullOrEmpty(value);
            element.NumberFormatId = Table.Worksheet.Workbook.StyleRegistry.IdOf(value);
            Table.MarkChanged();
        }
    }

    public override XlPivotFieldCalculation Calculation
    {
        get => Calculations.Read(element.ShowDataAs?.Value);
        set
        {
            element.ShowDataAs = value == XlPivotFieldCalculation.xlNoAdditionalCalculation ? null : Calculations[value];
            Table.MarkChanged();
        }
    }

    private List<S.DataField> Siblings => element.Parent?.Elements<S.DataField>().ToList() ?? throw NotAvailable();

    public static S.DataConsolidateFunctionValues? ToAttribute(XlConsolidationFunction function) =>
        function == XlConsolidationFunction.xlSum ? null : Functions[function];

    /// <summary>First word of the default name.</summary>
    public static string LabelOf(XlConsolidationFunction function) => function switch
    {
        XlConsolidationFunction.xlStDev => "StdDev",
        XlConsolidationFunction.xlStDevP => "StdDevp",
        XlConsolidationFunction.xlCountNums => "Count",
        _ => function.ToString()[2..],
    };
}
