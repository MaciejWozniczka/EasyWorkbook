# EasyWorkbook

Read and write Excel files in .NET with the object model you know from VBA. Excel does not have to be installed,
so the library works on servers, on Linux and in containers. MIT licensed.

```
dotnet add package EasyWorkbook
```

```csharp
using EasyWorkbook;

using var app = new Application();
var wb = app.Workbooks.Open("report.xlsx");
var ws = wb.Worksheets["Data"];

var lastRow = ws.Cells[ws.Rows.Count, 1].End[XlDirection.xlUp].Row;

ws.Cells[lastRow + 1, 1].Value = "Total";
ws.Cells[lastRow + 1, 2].Formula = $"=SUM(B2:B{lastRow})";

wb.SaveAs("report-done.xlsx");
```

## From VBA to C#

Names of objects, members, arguments and constants are the same as in VBA. C# needs a few differences:

| VBA | C# |
| --- | --- |
| `Range("A1")`, `Cells(1, 1)` | `Range["A1"]`, `Cells[1, 1]` |
| `rng.Offset(1, 0)`, `rng.Resize(5, 2)` | `rng.Offset[1, 0]`, `rng.Resize[5, 2]` |
| `rng.End(xlUp)` | `rng.End[XlDirection.xlUp]` |
| `Range("A1") = 5` | `Range["A1"].Value = 5` |
| `Sheets.Add After:=ws` | `Sheets.Add(After: ws)` |
| `rng.Address(False, False)` | `rng.GetAddress(false, false)` |
| `For Each c In rng` | `foreach (var c in rng)` |

To write constants as in VBA, just `xlUp`, add this to the project file. It also makes `Range` mean the range of
EasyWorkbook and not the one from `System`:

```xml
<PropertyGroup>
  <EasyWorkbookUsings>enable</EasyWorkbookUsings>
</PropertyGroup>
```

Macros can be moved almost line by line. Switches such as `ScreenUpdating`, `DisplayAlerts` and `Calculation` are
accepted and have no effect, because there is no Excel window:

```csharp
app.ScreenUpdating = false;
app.Range["A2:A3"].Select();
app.Selection.AutoFill(app.Range["A2:A100"]);
app.ActiveCell.Characters[1, 5].Font.Bold = true;

ws.Range["A1:D500"].RemoveDuplicates(Columns: [1, 2], Header: XlYesNoGuess.xlYes);
ws.Columns["F"].TextToColumns(Semicolon: true);

// SpecialCells returns null where VBA raises an error
ws.UsedRange.Columns[1].SpecialCells(XlCellType.xlCellTypeBlanks)?.EntireRow.Delete();
ws.UsedRange.SpecialCells(XlCellType.xlCellTypeVisible)?.Copy(report.Range["A1"]);
```

## Working with .NET data

These members do not exist in VBA, but save many loops:

```csharp
public record Order(int Id, [property: DisplayName("Client name")] string Client, decimal? Price, DateTime Date);

// A list of objects as a table: headers come from the properties, texts never become formulas
var data = ws.Range["A1"].CopyFromCollection(orders);
ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, data).Name = "Orders";
ws.Columns["A:D"].AutoFit();

// And back: columns are matched by name, in any order
List<Order> orders = ws.Range["A1"].CurrentRegion.ToCollection<Order>();

// One cell, converted
var count = ws.Range["B2"].GetValue<int>();      // 0 for an empty cell
var date = ws.Range["B3"].GetValue<DateOnly?>(); // null for an empty cell

// ADO.NET
ws.Range["A2"].CopyFromRecordset(reader);        // without headers, as in VBA
DataTable table = ws.UsedRange.ToDataTable();
```

In ASP.NET, a file can be returned without saving it on disk:

```csharp
app.MapGet("/report", () =>
{
    using var excel = new Application();
    var wb = excel.Workbooks.Add();
    wb.Worksheets[1].Range["A1"].CopyFromCollection(orders);
    var stream = new MemoryStream();
    wb.SaveAs(stream);
    stream.Position = 0;
    return Results.File(stream, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "report.xlsx");
});
```

## Files with a password

```csharp
var wb = app.Workbooks.Open("salaries.xlsx", Password: "secret");
wb.Save();                                         // still encrypted

wb.SaveAs("copy.xlsx", Password: "another");       // a new password
wb.Password = "";                                  // no password from the next save on
```

Files are encrypted with AES-256, as in current versions of Excel. A missing or wrong password throws an
`UnauthorizedAccessException`. There is no way to recover a lost password.

## Good to know

- **Formulas are calculated by Excel.** The library stores them and Excel calculates them when it opens the file.
  Reading the value of a formula you have just written throws an exception. In Protected View, Excel shows results
  only after "Enable Editing".
- **Formulas use English names and commas**, as `Formula` does in VBA: `=SUM(A1,B1)`, not `=SUMA(A1;B1)`. Formulas with
  semicolons or missing brackets are rejected at once.
- **`Formula2` spills.** Use it for `FILTER`, `UNIQUE`, `SORT` and similar functions of Excel 2021 and 365.
- **`AutoFit` is approximate.** Text is measured without fonts, and formulas that Excel has not calculated yet are
  skipped.
- **Protection is not encryption.** `Protect` prevents accidental changes, and this library ignores it. To encrypt a
  file, save it with a password.
- **Text stays text.** `Value = "123"` stores text, while VBA would convert it to a number. As in VBA, text that
  starts with `=` becomes a formula; put an apostrophe in front of untrusted text to prevent that. Lists and data
  tables are safe: their text is never a formula.
- **Nothing is lost.** Parts of a file that the library does not support yet are written back unchanged.
- **One `Application` per thread.** Instances are independent of each other.
- **`Range` also exists in `System`.** Use `var`, `EasyWorkbookUsings`, or `using Range = EasyWorkbook.Range;`.

## Supported files

`.xlsx`, `.xlsm`, `.xltx` and `.xltm`, on .NET 8 and later. Files with a password can be opened
and saved. `.xls`, `.xlsb` and "Strict Open XML" are not supported.

## Features

- Workbooks: `Add`, `Open`, `Save`, `SaveAs`, `SaveCopyAs`, `Close`, from paths and streams, with or without a `Password`
- Worksheets: `Add`, `Copy`, `Move`, `Delete`, `Name`, `Visible`, `UsedRange`
- Ranges: `Offset`, `Resize`, `End`, `CurrentRegion`, `Union`, `Intersect`, `EntireRow`, `EntireColumn`
- Data: `Value`, `Value2`, `Text`, `Characters`, `Copy`, `Cut`, `PasteSpecial`, `Insert`, `Delete`, `Find`, `Replace`, `Sort`,
  `AutoFill`, `RemoveDuplicates`, `SpecialCells`, `TextToColumns`
- .NET data: `CopyFromCollection`, `CopyFromRecordset`, `ToCollection`, `ToDataTable`, `GetValue`
- Formulas: `Formula`, `Formula2`, `FormulaR1C1`, `FormulaArray`; references are kept correct when cells or sheets move
- Defined names
- Formats: `Font`, `Interior`, `Borders`, `NumberFormat`, alignment, `Style`, `Merge`, `ColumnWidth`, `RowHeight`,
  `AutoFit`, `Group`
- Conditional formats: values, formulas, text, highest values, averages, duplicates, color scales, data bars, icon sets
- Tables: `ListObjects`, `ListColumns`, `ListRows`, totals, and references such as `Range["Orders[Price]"]` and `[@Price]`
- `AutoFilter`, `Validation`, `Hyperlinks`, comments, `Shapes.AddPicture`, `Shapes.AddTextbox`
- Charts: `ChartObjects.Add`, `Shapes.AddChart2`, `SetSourceData`, `SeriesCollection`, `Axes`, combination charts,
  secondary axes, data labels, trendlines; column, bar, line, area, pie, doughnut, radar, scatter and bubble
- Pivot tables: `PivotCaches.Create`, `CreatePivotTable`, `PivotFields`, `Orientation`, `AddDataField`, `PivotItems`,
  `CurrentPage`, `CalculatedFields`, `AutoSort`, `RowAxisLayout`, `TableStyle2`; Excel fills them when the file is opened
- Macros: `VBProject`, `VBComponents` (`Add`, `Import`, `Export`, `Remove`), `CodeModule` (`Lines`, `AddFromString`, `InsertLines`,
  `ReplaceLine`, `DeleteLines`), `Shapes.AddShape` with `OnAction`; code is edited, never run
- `ActiveCell`, `Selection`, `ActiveWindow` (frozen panes, zoom), `Tab.Color`, `Protect` for sheets and workbooks
- Printing: `PageSetup`, with headers of the first and of even pages, `HPageBreaks`, `VPageBreaks`
- File properties: `Title`, `Author`, `BuiltinDocumentProperties`
