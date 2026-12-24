using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Tests;

public class PivotTableTests : SheetTest
{
    private readonly Worksheet _report;

    public PivotTableTests()
    {
        Ws.Name = "Data";
        Ws.Range["A1:F6"].Value = new object?[,]
        {
            { "Region", "Product", "Date", "Sales", "Unit cost", "Paid" },
            { "South", "Tea", new DateTime(2026, 1, 5), 100, 1.5, true },
            { "North", "Tea", new DateTime(2026, 1, 6), 80, 1.5, false },
            { "South", "Coffee", new DateTime(2026, 2, 1), 200, 2.5, true },
            { "north", "Milk", new DateTime(2026, 2, 1), 50, 1, true },
            { null, "Milk", new DateTime(2026, 3, 1), 70, 1, null },
        };
        _report = Wb.Worksheets.Add(After: Ws);
        _report.Name = "Report";
    }

    [Fact]
    public void Table_is_valid_and_read_back()
    {
        var table = AddTable();
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Product"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Paid"].Orientation = XlPivotFieldOrientation.xlColumnField;
        table.PivotFields["Date"].Orientation = XlPivotFieldOrientation.xlPageField;
        var sales = table.AddDataField(table.PivotFields["Sales"]);
        sales.NumberFormat = "#,##0.00";

        var read = Wb.Reopen().Worksheets["Report"].PivotTables["Costs"];

        Assert.Equal(["Region", "Product"], read.RowFields.Select(field => field.Name));
        Assert.Equal(["Paid"], read.ColumnFields.Select(field => field.Name));
        Assert.Equal(["Date"], read.PageFields.Select(field => field.Name));
        Assert.Equal("Sum of Sales", read.DataFields[1].Name);
        Assert.Equal("Sales", read.DataFields[1].SourceName);
        Assert.Equal("#,##0.00", read.DataFields[1].NumberFormat);
        Assert.Equal(XlConsolidationFunction.xlSum, read.DataFields[1].Function);
        Assert.Equal(["North", "South", "(blank)"], read.PivotFields["Region"].PivotItems.Select(item => item.Name));
        Assert.Equal(["FALSE", "TRUE", "(blank)"], read.PivotFields["Paid"].PivotItems.Select(item => item.Name));
        Assert.Equal(
            new DateTime(2026, 1, 5).ToString("d", CultureInfo.CurrentCulture), read.PivotFields["Date"].PivotItems[1].Name);
        Assert.True(read.PivotCache.RefreshOnFileOpen);
        Assert.Equal("Data!A1:F6", read.SourceData);
        Assert.Equal("$A$3", read.TableRange1.Cells[1].Address);
    }

    [Theory]
    [InlineData("Data!A1:F6")]
    [InlineData("Data!R1C1:R6C6")]
    [InlineData("=Data!$A$1:$F$6")]
    public void Source_can_be_an_address(string address)
    {
        var table = Wb.PivotCaches.Create(XlPivotTableSourceType.xlDatabase, address).CreatePivotTable("Report!R3C1", "T");

        Assert.Equal(6, table.PivotFields.Count);
        Assert.Equal("$A$3", table.TableRange1.Cells[1].Address);
    }

    [Fact]
    public void Source_can_be_a_table_that_grows()
    {
        var list = Ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, Ws.Range["A1:F6"]);
        var table = Wb.PivotCaches.Create(XlPivotTableSourceType.xlDatabase, list).CreatePivotTable(_report.Range["A3"]);
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        list.Name = "Sales2026";
        list.ListRows.Add();
        Ws.Range["A7:B7"].Value = new object[,] { { "East", "Tea" } };
        list.ShowTotals = true;

        table.RefreshTable();

        Assert.Equal("Sales2026", table.SourceData);
        Assert.Equal(["North", "South", "(blank)", "East"], table.PivotFields["Region"].PivotItems.Select(item => item.Name));
        Wb.SaveValid();
    }

    [Fact]
    public void Several_values_form_a_field()
    {
        var table = AddTable();
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Sales"].Orientation = XlPivotFieldOrientation.xlDataField;
        Assert.Equal(0, table.ColumnFields.Count);
        table.AddDataField(table.PivotFields["Sales"], "Average sale", XlConsolidationFunction.xlAverage);
        Assert.Equal("Values", table.ColumnFields[1].Name);
        Assert.Equal(3, table.TableRange1.Columns.Count);
        Wb.SaveValid();

        table.DataPivotField.Orientation = XlPivotFieldOrientation.xlRowField;
        table.DataPivotField.Position = 1;
        Assert.Equal(["Values", "Region"], table.RowFields.Select(field => field.Name));
        Wb.SaveValid();

        table.PivotFields["Average sale"].Orientation = XlPivotFieldOrientation.xlHidden;
        Assert.Equal(["Region"], table.RowFields.Select(field => field.Name));
        Assert.Equal(["Sum of Sales"], table.DataFields.Select(field => field.Name));
        Wb.SaveValid();
    }

    [Theory]
    [InlineData(XlConsolidationFunction.xlCount, "Count of Sales")]
    [InlineData(XlConsolidationFunction.xlAverage, "Average of Sales")]
    [InlineData(XlConsolidationFunction.xlStDevP, "StdDevp of Sales")]
    [InlineData(XlConsolidationFunction.xlVar, "Var of Sales")]
    public void Function_changes_the_default_name(XlConsolidationFunction function, string name)
    {
        var field = AddTable().AddDataField(_report.PivotTables[1].PivotFields["Sales"]);
        field.Function = function;
        field.Calculation = XlPivotFieldCalculation.xlPercentOfTotal;

        var read = Wb.Reopen().Worksheets["Report"].PivotTables[1].DataFields[1];

        Assert.Equal((function, name), (read.Function, read.Name));
        Assert.Equal(XlPivotFieldCalculation.xlPercentOfTotal, read.Calculation);
    }

    [Fact]
    public void Text_is_counted_and_names_are_unique()
    {
        var table = AddTable();
        var product = table.PivotFields["Product"];

        Assert.Equal("Count of Product", table.AddDataField(product).Name);
        Assert.Equal("Count of Product2", table.AddDataField(product).Name);
        Assert.Throws<ArgumentException>(() => table.AddDataField(product, "Region"));
    }

    [Fact]
    public void Items_can_be_hidden_moved_and_renamed()
    {
        var table = AddTable();
        var region = table.PivotFields["Region"];
        region.Orientation = XlPivotFieldOrientation.xlRowField;
        region.PivotItems["(blank)"].Visible = false;
        region.PivotItems["South"].Position = 1;
        region.PivotItems["North"].Name = "N";
        Assert.Equal(["South", "N", "(blank)"], region.PivotItems.Select(item => item.Name));
        region.PivotItems["N"].Visible = false;

        Assert.Throws<InvalidOperationException>(() => region.PivotItems["South"].Visible = false);
        var read = Wb.Reopen().Worksheets["Report"].PivotTables[1];
        Assert.Equal([true, false, false], read.PivotFields["Region"].PivotItems.Select(item => item.Visible));
        read.ClearAllFilters();
        Assert.All(read.PivotFields["Region"].PivotItems, item => Assert.True(item.Visible));
    }

    [Fact]
    public void Filter_selects_one_or_several_items()
    {
        var table = AddTable("A1");
        var region = table.PivotFields["Region"];
        region.Orientation = XlPivotFieldOrientation.xlPageField;
        Assert.Equal("$A$3", table.TableRange1.Cells[1].Address);
        Assert.Equal("$A$1", table.TableRange2.Cells[1].Address);
        Assert.Equal("(All)", region.CurrentPage);

        region.CurrentPage = "South";
        region.PivotItems["South"].Position = 1;
        Assert.Equal("South", Wb.Reopen().Worksheets["Report"].PivotTables[1].PivotFields["Region"].CurrentPage);

        region.PivotItems["North"].Visible = false;
        Assert.Equal("(Multiple Items)", region.CurrentPage);
        Assert.True(region.EnableMultiplePageItems);
        region.EnableMultiplePageItems = false;
        Assert.Equal("(All)", region.CurrentPage);
        Wb.SaveValid();
    }

    [Fact]
    public void Fields_can_be_moved()
    {
        var table = AddTable();
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Product"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Product"].Position = 1;
        Assert.Equal(["Product", "Region"], table.RowFields.Select(field => field.Name));

        table.PivotFields["Product"].Orientation = XlPivotFieldOrientation.xlPageField;
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlHidden;
        Assert.Equal(0, table.RowFields.Count);
        Assert.Equal(1, table.PageFields[1].Position);
        Assert.Throws<ArgumentOutOfRangeException>(() => table.PageFields[1].Position = 2);
        Wb.SaveValid();
    }

    [Fact]
    public void Calculated_field_is_added_to_tables_with_the_same_cache()
    {
        var table = AddTable();
        var other = table.PivotCache.CreatePivotTable(_report.Range["H3"]);
        var margin = table.CalculatedFields.Add("Margin", "=Sales-'Unit cost'");
        table.AddDataField(margin);

        var read = Wb.Reopen().Worksheets["Report"];

        Assert.Equal("=Sales-'Unit cost'", read.PivotTables[other.Name].CalculatedFields["Margin"].Formula);
        Assert.Equal("Sum of Margin", read.PivotTables["Costs"].DataFields[1].Name);
        Assert.Single(read.Parent.PivotCaches);
        Assert.Throws<InvalidOperationException>(() => margin.Orientation = XlPivotFieldOrientation.xlRowField);
    }

    [Theory]
    [InlineData(XlLayoutRowType.xlTabularRow, 3)]
    [InlineData(XlLayoutRowType.xlOutlineRow, 3)]
    [InlineData(XlLayoutRowType.xlCompactRow, 2)]
    public void Layout_and_style_are_valid(XlLayoutRowType layout, int columns)
    {
        var table = AddTable();
        table.RowAxisLayout(layout);
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Product"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Region"].Subtotals[1] = false;
        table.AddDataField(table.PivotFields["Sales"]);
        table.SubtotalLocation(XlSubtotalLocationType.xlAtBottom);
        table.PivotFields["Region"].AutoSort(XlSortOrder.xlDescending, "Sum of Sales");
        table.PivotFields["Product"].AutoSort(XlSortOrder.xlAscending, "Product");
        table.TableStyle2 = "PivotStyleMedium9";
        table.ShowTableStyleRowStripes = true;
        table.ColumnGrand = false;
        table.NullString = "-";

        var read = Wb.Reopen().Worksheets["Report"].PivotTables[1];

        Assert.Equal("PivotStyleMedium9", read.TableStyle2);
        Assert.False(read.ColumnGrand);
        Assert.True(read.RowGrand);
        Assert.Equal("-", read.NullString);
        Assert.False(read.PivotFields["Region"].Subtotals[1]);
        Assert.Equal(columns, (int)read.Definition.Location!.FirstDataColumn!.Value + 1);
    }

    [Fact]
    public void Source_can_be_extended_with_rows_and_columns()
    {
        var table = AddTable();
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        Ws.Range["A7"].Value = "West";
        Ws.Range["G1:G7"].Value = "Note";

        table.SourceData = Ws.Range["A1:G7"];

        Assert.Equal("Note", table.PivotFields[7].Name);
        Assert.NotNull(table.PivotFields["Region"].PivotItems["West"]);
        Wb.SaveValid();
    }

    [Fact]
    public void Inserted_rows_and_a_new_sheet_name_are_followed()
    {
        var table = AddTable();
        Ws.Rows[1].Insert();
        Ws.Name = "My data";
        _report.Rows["1:2"].Insert();

        Assert.Equal("'My data'!A2:F7", table.SourceData);
        Assert.Equal("$A$5", table.TableRange1.Cells[1].Address);
        table.RefreshTable();
    }

    [Fact]
    public void Deleted_table_leaves_no_cache()
    {
        AddTable().TableRange2.Clear();
        Assert.Empty(_report.PivotTables);
        Wb.SaveValid();
        Assert.Empty(Wb.PivotCaches);

        AddTable();
        _report.Delete();
        Wb.SaveValid();
        Assert.Empty(Wb.PivotCaches);
    }

    [Fact]
    public void Copied_sheet_shares_the_cache()
    {
        AddTable().PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        _report.Copy(After: _report);

        var read = Wb.Reopen();

        Assert.Single(read.PivotCaches);
        Assert.Equal("Region", read.Worksheets["Report (2)"].PivotTables[1].RowFields[1].Name);
        using var file = Wb.SaveValid();
        using var document = SpreadsheetDocument.Open(file, isEditable: false);
        Assert.Single(document.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).Select(part => part.PivotTableCacheDefinitionPart!.Uri).Distinct());
    }

    [Fact]
    public void Sheet_with_source_and_table_works_in_another_workbook()
    {
        var cache = Wb.PivotCaches.Create(XlPivotTableSourceType.xlDatabase, Ws.Range["A1:F6"]);
        cache.CreatePivotTable(Ws.Range["H3"]).AddDataField(Ws.PivotTables[1].PivotFields["Sales"]).NumberFormat = "0.000";
        cache.CreatePivotTable(Ws.Range["M3"]);
        AddTable();
        Ws.Copy();
        var target = App.ActiveWorkbook!;
        _report.Copy(After: target.Worksheets[1]);

        var read = target.Reopen();

        Assert.Single(read.PivotCaches);
        Assert.Equal("0.000", read.Worksheets["Data"].PivotTables[1].DataFields[1].NumberFormat);
        Assert.Empty(read.Worksheets["Report"].PivotTables);
        read.Worksheets["Data"].PivotTables[2].RefreshTable();
    }

    [Fact]
    public void Table_filled_by_excel_can_be_changed()
    {
        var created = AddTable();
        created.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlRowField;
        created.AddDataField(created.PivotFields["Sales"]);
        using var stream = Wb.SaveValid();
        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            var part = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
            var records = part.AddNewPart<PivotTableCacheRecordsPart>();
            records.PivotCacheRecords = new S.PivotCacheRecords { Count = 0 };
            part.PivotCacheDefinition!.Id = part.GetIdOfPart(records);
            part.PivotCacheDefinition.SaveData = null;
            part.PivotCacheDefinition.RefreshOnLoad = null;
            var definition = document.WorkbookPart.WorksheetParts.SelectMany(sheet => sheet.PivotTableParts).Single().PivotTableDefinition!;
            definition.RowItems = new S.RowItems(new S.RowItem(new S.MemberPropertyIndex())) { Count = 1 };
            definition.Location!.Reference = "A3:B7";
            definition.Formats = new S.Formats(new S.Format(new S.PivotArea(new S.PivotAreaReferences(
                new S.PivotAreaReference(new S.FieldItem { Val = 1 }) { Field = 0, Count = 1 }) { Count = 1 }))) { Count = 1 };
        }

        stream.Position = 0;
        var read = App.Workbooks.Open(stream);
        var table = read.Worksheets["Report"].PivotTables[1];
        table.TableStyle2 = "PivotStyleDark1";
        Assert.False(table.PivotCache.RefreshOnFileOpen);

        table.PivotFields["Region"].PivotItems["North"].Visible = false;
        Assert.True(table.PivotCache.RefreshOnFileOpen);
        Assert.NotNull(table.PivotCache.Part.PivotTableCacheRecordsPart);
        Assert.Null(table.Definition.RowItems);
        Assert.Equal("$A$3:$B$7", table.TableRange1.Address);

        table.PivotFields["Product"].Orientation = XlPivotFieldOrientation.xlColumnField;
        table.PivotFields["Region"].Orientation = XlPivotFieldOrientation.xlHidden;
        Assert.Null(table.PivotCache.Part.PivotTableCacheRecordsPart);
        Assert.Null(table.Definition.Formats);
        read.SaveValid();
    }

    [Fact]
    public void Wrong_source_is_explained()
    {
        Ws.Range["B1"].Value = null;
        Assert.Throws<ArgumentException>(() => Create(Ws.Range["A1:F6"]));
        Assert.Throws<ArgumentException>(() => Create(Ws.Range["C1:D1"]));
        Assert.Throws<ArgumentException>(() => Create("Nothing!A1:B2"));
        Assert.Throws<ArgumentException>(() => Create(5));
        Wb.SaveValid();
        Assert.Empty(Wb.PivotCaches);
    }

    [Fact]
    public void Members_of_other_kinds_of_fields_are_refused()
    {
        var table = AddTable();

        Assert.Throws<InvalidOperationException>(() => table.PivotFields["Region"].Function);
        Assert.Throws<InvalidOperationException>(() => table.PivotFields["Region"].PivotItems);
        Assert.Throws<InvalidOperationException>(() => table.AddDataField(table.PivotFields["Sales"]).CurrentPage);
        Assert.Throws<InvalidOperationException>(() => table.DataPivotField.Formula);
    }

    [Fact]
    public void Repeated_headers_get_numbers()
    {
        Ws.Range["B1"].Value = "Region";

        Assert.Equal("Region2", AddTable().PivotFields[2].Name);
    }

    private PivotCache Create(object source) => Wb.PivotCaches.Create(XlPivotTableSourceType.xlDatabase, source);

    private PivotTable AddTable(string destination = "A3") => Create(Ws.Range["A1:F6"]).CreatePivotTable(_report.Range[destination], "Costs");
}
