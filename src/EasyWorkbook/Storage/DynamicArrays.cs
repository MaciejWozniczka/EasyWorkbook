using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2019.Excel.DynamicArray;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>
/// Marks formulas whose results spill to other cells. Files store them as array formulas with a link to a record in the
/// metadata of the workbook.
/// </summary>
internal static class DynamicArrays
{
    private const string TypeName = "XLDAPR";
    private const string ExtensionUri = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";

    /// <summary>Finds or adds the record and returns its number, as stored in cells.</summary>
    public static string Register(WorkbookPart workbook)
    {
        var part = workbook.CellMetadataPart ?? workbook.AddNewPart<CellMetadataPart>();
        var metadata = part.Metadata ??= new S.Metadata();

        var types = metadata.GetOrAddChild<S.MetadataTypes>();
        var type = FindOrAppend(types, item => item.Name?.Value == TypeName, CreateType);
        types.Count = (uint)types.ChildElements.Count;

        var properties = metadata.Elements<S.FutureMetadata>().FirstOrDefault(item => item.Name?.Value == TypeName);
        if (properties is null)
        {
            properties = new S.FutureMetadata { Name = TypeName };
            metadata.AddNext(properties);
        }

        var property = FindOrAppend(properties, IsSpilling, CreateProperties);
        properties.Count = (uint)properties.Elements<S.FutureMetadataBlock>().Count();

        var cells = metadata.GetOrAddChild<S.CellMetadata>();
        var cell = FindOrAppend(
            cells,
            block => block.ChildElements.Count == 1 && block.GetFirstChild<S.MetadataRecord>() is { } record
                && record.TypeIndex?.Value == type && record.Val?.Value == property - 1,
            () => new S.MetadataBlock(new S.MetadataRecord { TypeIndex = type, Val = property - 1 }));
        cells.Count = (uint)cells.ChildElements.Count;
        return cell.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>Replaces links to the metadata of another workbook, which would point to unrelated records.</summary>
    public static void Import(Cell cell, WorkbookPart workbook)
    {
        cell.CellMetadata = cell is { CellMetadata: not null, Formula.ArrayReference: not null } ? Register(workbook) : null;
        cell.ValueMetadata = null;
    }

    /// <summary>Removes results that the formula put in other cells. Left there, they would block the next results.</summary>
    public static void ClearSpill(SheetData data, int row, int column, Cell cell)
    {
        if (cell is not { CellMetadata: not null, Formula.ArrayReference: { } reference })
        {
            return;
        }

        foreach (var (otherRow, otherColumn, other) in data.CellsIn(A1.Parse(reference)))
        {
            if ((otherRow, otherColumn) != (row, column))
            {
                other.SetContent(null, null);
            }
        }
    }

    /// <summary>Returns the position of the item, counting from 1.</summary>
    private static uint FindOrAppend<T>(OpenXmlCompositeElement parent, Func<T, bool> isMatch, Func<T> create)
        where T : OpenXmlElement
    {
        var items = parent.Elements<T>().ToList();
        var index = items.FindIndex(item => isMatch(item));
        if (index < 0)
        {
            index = items.Count;
            parent.AppendChild(create());
        }

        return (uint)index + 1;
    }

    private static bool IsSpilling(S.FutureMetadataBlock block) =>
        block.Descendants<DynamicArrayProperties>().Any(item => item.FDynamic?.Value == true && item.FCollapsed?.Value != true);

    private static S.FutureMetadataBlock CreateProperties() => new(new S.ExtensionList(
        new S.Extension(new DynamicArrayProperties { FDynamic = true, FCollapsed = false }) { Uri = ExtensionUri }));

    private static S.MetadataType CreateType() => new()
    {
        Name = TypeName,
        MinSupportedVersion = 120000,
        Copy = true,
        PasteAll = true,
        PasteValues = true,
        Merge = true,
        SplitFirst = true,
        RowColumnShift = true,
        ClearFormats = true,
        ClearComments = true,
        Assign = true,
        Coerce = true,
        CellMeta = true,
    };
}
