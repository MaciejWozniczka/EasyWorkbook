using EasyWorkbook.Samples;

// Writes one file per feature area, to be checked in Excel. Usage: dotnet run -- <folder>
var folder = Directory.CreateDirectory(args.Length > 0 ? args[0] : "output").FullName;

CellsSample.Create(Path.Combine(folder, "1-cells-and-formulas.xlsx"));
FormattingSample.Create(Path.Combine(folder, "2-formatting.xlsx"));
ChartsSample.Create(Path.Combine(folder, "3-charts.xlsx"));
PivotTablesSample.Create(Path.Combine(folder, "4-pivot-tables.xlsx"));
MacrosSample.Create(Path.Combine(folder, "5-macros.xlsm"));
DataSample.Create(Path.Combine(folder, "6-dotnet-data.xlsx"));
MacroStyleSample.Create(Path.Combine(folder, "7-macro-style.xlsx"));
PasswordSample.Create(Path.Combine(folder, "8-password-test.xlsx"));

Console.WriteLine($"Files are in {folder}");
