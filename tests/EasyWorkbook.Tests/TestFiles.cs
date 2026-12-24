using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace EasyWorkbook.Tests;

/// <summary>Saves workbooks and checks the result against the Open XML schema.</summary>
internal static class TestFiles
{
    public static MemoryStream SaveValid(this Workbook workbook)
    {
        var stream = new MemoryStream();
        workbook.SaveAs(stream);
        stream.Position = 0;
        using (var document = SpreadsheetDocument.Open(stream, isEditable: false))
        {
            var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document)
                .Select(error => $"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}")
                .Concat(EmptyAttributes(document))
                .ToList();
            Assert.True(errors.Count == 0, string.Join(Environment.NewLine, errors));
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>Excel is stricter than the schema about attributes without a value.</summary>
    private static IEnumerable<string> EmptyAttributes(SpreadsheetDocument document) => document.WorkbookPart!.WorksheetParts
        .SelectMany(part => part.Worksheet!.Descendants())
        .Concat(document.WorkbookPart.WorkbookStylesPart?.Stylesheet?.Descendants() ?? [])
        .SelectMany(element => element.GetAttributes().Where(item => item.Value == string.Empty).Select(item => $"{element.LocalName} has an empty {item.LocalName}"));

    /// <summary>Saves the workbook, checks it and opens the result again.</summary>
    public static Workbook Reopen(this Workbook workbook)
    {
        using var stream = workbook.SaveValid();
        return workbook.Application.Workbooks.Open(stream);
    }

    /// <summary>Pretends that Excel calculated every formula, giving each the same result.</summary>
    public static Workbook ReopenCalculated(this Workbook workbook, string result = "1")
    {
        using var stream = workbook.SaveValid();
        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            foreach (var part in document.WorkbookPart!.WorksheetParts)
            {
                foreach (var cell in part.Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Where(cell => cell.CellFormula is not null))
                {
                    cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue(result);
                }
            }
        }

        stream.Position = 0;
        return workbook.Application.Workbooks.Open(stream);
    }
}
