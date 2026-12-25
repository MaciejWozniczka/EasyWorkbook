using System.ComponentModel;
using System.Data;
using System.Globalization;

namespace EasyWorkbook.Tests;

public class DataTests : SheetTest
{
    private static readonly Order[] Orders =
    [
        new(1, "=cmd|'/c calc'!A1", 12.5m, new DateTime(2026, 12, 24), Status.Paid) { Note = "hidden" },
        new(2, "Łódź", null, new DateTime(2026, 12, 25, 8, 30, 0), Status.New),
    ];

    private enum Status
    {
        New,
        Paid,
    }

    [Fact]
    public void Records_travel_to_a_sheet_and_back()
    {
        var written = Ws.Range["B2"].CopyFromCollection(Orders);
        var sheet = Wb.Reopen().Worksheets[1];

        Assert.Equal("$B$2:$F$4", written.Address);
        Assert.Equal(["Id", "Client name", "Price", "Date", "Status"], sheet.Range["B2:F2"].Select(cell => cell.Text));
        Assert.False(sheet.UsedRange.HasFormula);
        Assert.Equal("Paid", sheet.Range["F3"].Value);
        Assert.Equal(Orders.Select(order => order with { Note = null }), sheet.Range["B2"].CurrentRegion.ToCollection<Order>());
    }

    [Fact]
    public void Whole_columns_and_tables_with_totals_can_be_read()
    {
        var table = Ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, Ws.Range["A1"].CopyFromCollection(Orders));
        Assert.Equal(2, Ws.Range["A:E"].ToCollection<Order>().Count);

        table.ShowTotals = true;
        Assert.Equal([1, 2], table.Range.ToCollection<Order>().Select(order => order.Id));
        Assert.Equal(2, table.Range.ToDataTable().Rows.Count);
    }

    [Fact]
    public void Classes_match_columns_in_any_order_and_blank_rows_are_skipped()
    {
        Ws.Range["A1:C1"].Value = new[] { "unit PRICE", "Other", "Name" };
        Ws.Range["A2:C2"].Value = new object[] { 1.5, "x", "first" };
        Ws.Range["C4"].Value = "second";

        var items = Ws.Range["A1:C10"].ToCollection<Product>();

        Assert.Equal([("first", 1.5), ("second", 0)], items.Select(item => (item.Name, item.UnitPrice)));
    }

    [Fact]
    public void Simple_values_use_one_column_and_no_header()
    {
        Ws.Range["A1"].CopyFromCollection(new[] { "=1+1", "'b", "c" });

        Assert.Equal(["=1+1", "'b", "c"], Wb.Reopen().Worksheets[1].Range["A1:A3"].ToCollection<string>());
        Assert.Equal("$C$5", Ws.Range["C5"].CopyFromCollection(Array.Empty<int>()).Address);
        Assert.Equal("$C$5:$G$5", Ws.Range["C5"].CopyFromCollection(Array.Empty<Order>()).Address);
    }

    [Fact]
    public void Mistakes_in_data_are_explained()
    {
        Ws.Range["A1:B1"].Value = new[] { "Id", "Price" };
        Ws.Range["A2:B2"].Value = new object[] { 1, "abc" };

        Assert.Contains("Sheet1!B2: 'abc'", Assert.Throws<FormatException>(() => Ws.Range["A1:B2"].ToCollection<Order>()).Message);
        Assert.Contains("Found: Id, Price", Assert.Throws<ArgumentException>(() => Ws.Range["A1:B2"].ToCollection<Unrelated>()).Message);
        Assert.Contains("CopyFromCollection", Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Value = new List<int>()).Message);
    }

    [Fact]
    public void Data_tables_travel_to_a_sheet_and_back()
    {
        using var data = new DataTable();
        data.Columns.Add("Name", typeof(string));
        data.Columns.Add("Count", typeof(int));
        data.Rows.Add("a", 1);
        data.Rows.Add("=b", DBNull.Value);

        Assert.Equal("$A$1:$B$2", Ws.Range["A1"].CopyFromRecordset(data).Address);
        Assert.Equal("$D$1:$E$3", Ws.Range["D1"].CopyFromRecordset(data, Headers: true).Address);
        using var result = Ws.Range["D1:E3"].ToDataTable();

        Assert.Equal([typeof(string), typeof(double)], result.Columns.Cast<DataColumn>().Select(column => column.DataType));
        Assert.Equal("=b", result.Rows[1]["Name"]);
        Assert.Equal(DBNull.Value, result.Rows[1]["Count"]);
    }

    [Fact]
    public void Repeated_and_empty_headers_get_unique_names()
    {
        Ws.Range["A1:C1"].Value = new object?[] { "x", "X", null };
        Ws.Range["A2:C2"].Value = 1;

        using var result = Ws.Range["A1:C2"].ToDataTable();

        Assert.Equal(["x", "X2", "Column3"], result.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
    }

    [Fact]
    public void GetValue_converts_to_the_requested_type()
    {
        var culture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo("pl-PL");
            Ws.Range["A1:A9"].Value = null;
            Ws.Range["A1"].Value = 5;
            Ws.Range["A2"].Value = "1,5";
            Ws.Range["A3"].Value = new DateTime(2026, 12, 24, 6, 0, 0);
            Ws.Range["A4"].Value = XlCVError.xlErrNA;
            Ws.Range["A5"].Value = "paid";
            Ws.Range["A6"].Value = TimeSpan.FromHours(30);

            Assert.Equal(5, Ws.Range["A1"].GetValue<int>());
            Assert.Equal(5m, Ws.Range["A1"].GetValue<decimal?>());
            Assert.Equal("5", Ws.Range["A1"].GetValue<string>());
            Assert.True(Ws.Range["A1"].GetValue<bool>());
            Assert.Equal(1.5, Ws.Range["A2"].GetValue<double>());
            Assert.Equal(new DateOnly(2026, 12, 24), Ws.Range["A3"].GetValue<DateOnly>());
            Assert.Equal(46380.25, Ws.Range["A3"].GetValue<double>());
            Assert.Equal(Status.Paid, Ws.Range["A5"].GetValue<Status>());
            Assert.Equal(TimeSpan.FromHours(30), Ws.Range["A6"].GetValue<TimeSpan>());
            Assert.Equal(0, Ws.Range["A9"].GetValue<int>());
            Assert.Null(Ws.Range["A9"].GetValue<int?>());
            Assert.Null(Ws.Range["A9"].GetValue<string>());
            Assert.Equal("#N/A", Ws.Range["A4"].GetValue<string>());
            Assert.Throws<FormatException>(() => Ws.Range["A4"].GetValue<int>());
            Assert.Throws<FormatException>(() => Ws.Range["A5"].GetValue<DateTime>());
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }
    }

    [Fact]
    public void Spilling_formulas_are_stored_with_metadata()
    {
        Ws.Range["A1:A3"].Value = 1;
        Ws.Range["C1"].Formula2 = "=UNIQUE(A1:A3)";
        Ws.Range["C1"].Copy(Ws.Range["E2"]);
        Ws.Copy(After: Ws);
        var other = App.Workbooks.Add();
        Ws.Copy(After: other.Worksheets[1]);

        var copy = Wb.Reopen().Worksheets[1];
        Assert.Equal("=UNIQUE(A1:A3)", copy.Range["C1"].Formula2);
        Assert.Equal("=UNIQUE(C2:C4)", copy.Range["E2"].Formula);
        Assert.Equal(["C1", "E2"], copy.Data.CellsIn(copy.UsedRange.FirstArea)
            .Where(item => item.Cell.CellMetadata == "1").Select(item => item.Cell.Formula!.ArrayReference));
        Assert.Single(copy.Workbook.Part.CellMetadataPart!.Metadata!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellMetadata>().Single());
        Assert.NotNull(other.Reopen().Part.CellMetadataPart);
    }

    [Fact]
    public void Old_results_of_a_spilling_formula_do_not_block_new_ones()
    {
        Ws.Range["C1"].Formula2 = "=UNIQUE(A1:A3)";
        var cell = Ws.Data.Find(1, 3)!;
        cell.Formula = cell.Formula! with { ArrayReference = "C1:C3" };
        Ws.Range["C2:C3"].Value = 7;

        Ws.Range["C1:C3"].Copy(Ws.Range["E1"]);
        Assert.Null(Ws.Range["E2"].Value);

        Ws.Range["C1"].Value = "x";
        Assert.Null(Ws.Range["C3"].Value);
    }

    [Fact]
    public void Optional_usings_list_every_enumeration()
    {
        var file = Path.Combine(AppContext.BaseDirectory, "EasyWorkbook.targets");
        var listed = System.Xml.Linq.XDocument.Load(file).Descendants("Using")
            .Where(item => item.Attribute("Static") is not null).Select(item => item.Attribute("Include")!.Value);
        var constants = typeof(Application).Assembly.GetExportedTypes().Where(type => type.IsEnum).ToList();

        Assert.Equal(constants.Select(type => type.FullName).Order(), listed.Order());
        Assert.Equal(constants.Sum(type => type.GetEnumNames().Length), constants.SelectMany(type => type.GetEnumNames()).Distinct().Count());
    }

    private sealed record Order(
        int Id,
        [property: DisplayName("Client name")] string Client,
        decimal? Price,
        DateTime Date,
        Status Status)
    {
        [Browsable(false)]
        public string? Note { get; init; }
    }

    private sealed class Product
    {
        public string? Name { get; set; }

        public double UnitPrice { get; set; }
    }

    private sealed class Unrelated
    {
        public string? Color { get; set; }
    }
}
