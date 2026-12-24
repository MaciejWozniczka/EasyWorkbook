using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook.Charts;

/// <summary>Finds the format of chart elements, most of which keep it in the same two children.</summary>
internal static class ShapeProperties
{
    public static ChartFormat FormatOf(Workbook workbook, OpenXmlCompositeElement owner) => new(
        workbook, isNeeded => isNeeded ? owner.GetOrAddChild<C.ChartShapeProperties>() : owner.GetFirstChild<C.ChartShapeProperties>());

    public static ChartFont FontOf(Workbook workbook, OpenXmlCompositeElement owner) => new(workbook, isNeeded =>
    {
        if (isNeeded && owner.GetFirstChild<C.TextProperties>() is null)
        {
            owner.AddChild(ChartBuilder.Text(size: 9, ChartBuilder.TextGray));
        }

        return owner.GetFirstChild<C.TextProperties>();
    });
}
