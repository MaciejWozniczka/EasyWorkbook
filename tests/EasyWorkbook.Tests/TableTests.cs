namespace EasyWorkbook.Tests;

public class TableTests : SheetTest
{
    [Fact]
    public void Table_exposes_its_parts()
    {
        var table = AddOrders();

        Assert.Equal("$A$1:$C$1", table.HeaderRowRange!.Address);
        Assert.Equal("$A$2:$C$4", table.DataBodyRange!.Address);
        Assert.Equal("$B$2:$B$4", Ws.Range["Orders[Quantity]"].Address);
        Assert.Equal("$A$1:$C$4", Ws.Range["Orders[#All]"].Address);
        Assert.Equal("Orders", Wb.Reopen().Worksheets[1].ListObjects[1].Name);
    }

    [Fact]
    public void Row_references_are_stored_in_full()
    {
        var table = AddOrders();
        table.ListColumns.Add().Name = "Total [zł]";
        table.ListColumns["Total [zł]"].DataBodyRange!.Formula = "=[@Quantity]*[@Price]";
        Ws.Range["F1"].Formula = "=SUM(Orders[Total '[zł']])";

        Assert.Equal("=Orders[[#This Row],[Quantity]]*Orders[[#This Row],[Price]]", Ws.Range["D3"].Formula);
        Assert.Throws<ArgumentException>(() => Ws.Range["F2"].Formula = "=[@Price]");
        table.ListColumns["Total [zł]"].Name = "Sum";
        table.Name = "Sales";
        Assert.Equal("=SUM(Sales[Sum])", Ws.Range["F1"].Formula);
        Assert.Equal("=Sales[[#This Row],[Quantity]]*Sales[[#This Row],[Price]]", Ws.Range["D3"].Formula);
        Wb.SaveValid();
    }

    [Fact]
    public void Changing_a_header_cell_renames_the_column()
    {
        AddOrders();
        Ws.Range["F1"].Formula = "=SUM(Orders[Price])";
        Ws.Range["C1"].Value = "Cost";

        Assert.Equal("=SUM(Orders[Cost])", Wb.Reopen().Worksheets[1].Range["F1"].Formula);
    }

    [Fact]
    public void Added_row_takes_formats_and_formulas()
    {
        var table = AddOrders();
        Ws.Range["C2:C4"].Formula = "=B2*2";
        Ws.Range["C2:C4"].NumberFormat = "0.00";
        Ws.Range["A6"].Value = "Below";

        var row = table.ListRows.Add();
        row.Range.Cells[1].Value = "New";
        table.ListRows.Add(1);

        Assert.Equal("$A$1:$C$6", table.Range.Address);
        Assert.Equal("New", Ws.Range["A6"].Value);
        Assert.Equal("=B6*2", Ws.Range["C6"].Formula);
        Assert.Equal("=B2*2", Ws.Range["C2"].Formula);
        Assert.Equal("0.00", Ws.Range["C6"].NumberFormat);
        Assert.Equal("Below", Ws.Range["A8"].Value);
        Wb.SaveValid();
    }

    [Fact]
    public void Empty_table_waits_for_the_first_row()
    {
        Ws.Range["A1:B1"].Value = new[] { "Name", "Age" };
        var table = Ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, Ws.Range["A1:B1"]);

        Assert.Empty(table.ListRows);
        Assert.Null(table.DataBodyRange);
        Wb.SaveValid();
        table.ListRows.Add().Range.Value = new object[] { "Adam", 5 };
        Assert.Equal("$A$2:$B$2", table.DataBodyRange!.Address);
        Assert.Single(table.ListRows);
        table.ListRows[1].Delete();
        Assert.Empty(table.ListRows);
    }

    [Fact]
    public void Totals_row_calculates_and_can_be_removed()
    {
        var table = AddOrders();
        table.ShowTotals = true;
        table.ListColumns["Quantity"].TotalsCalculation = XlTotalsCalculation.xlTotalsCalculationMax;

        Assert.Equal("Total", Ws.Range["A5"].Value);
        Assert.Equal("=SUBTOTAL(104,Orders[Quantity])", Ws.Range["B5"].Formula);
        Assert.Equal("=SUBTOTAL(109,Orders[Price])", Ws.Range["C5"].Formula);
        Assert.Equal("$A$2:$C$4", table.DataBodyRange!.Address);
        Wb.SaveValid();
        table.ListRows.Add();
        Assert.Equal("$A$6:$C$6", table.TotalsRowRange!.Address);
        table.ShowTotals = false;
        Assert.Equal("$A$1:$C$5", table.Range.Address);
        Wb.SaveValid();
    }

    [Theory]
    [InlineData(1, "$A$1:$D$4", "$B$2")]
    [InlineData(2, "$A$1:$D$4", "$A$2")]
    [InlineData(4, "$A$1:$D$4", "$A$2")]
    public void Columns_can_be_added_anywhere(int position, string address, string firstProduct)
    {
        var table = AddOrders();
        Ws.Range["D2"].Value = "Outside";

        var column = table.ListColumns.Add(position);

        Assert.Equal(address, table.Range.Address);
        Assert.Equal(position, column.Index);
        Assert.Equal("Outside", Ws.Range["E2"].Value);
        Assert.Equal("Apple", Ws.Range[firstProduct].Value);
        Assert.Equal(4, table.ListColumns.Select(item => item.Name).Distinct().Count());
        Wb.SaveValid();
    }

    [Fact]
    public void Tables_cannot_overlap_or_share_names()
    {
        AddOrders();

        Assert.Throws<InvalidOperationException>(() => Ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, Ws.Range["C3:E9"]));
        var other = Ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, Ws.Range["F1:G3"], XlYesNoGuess.xlNo);
        Assert.Equal("$F$1:$G$4", other.Range.Address);
        Assert.Equal("Column1", Ws.Range["F1"].Value);
        Assert.Throws<ArgumentException>(() => other.Name = "orders");
        Assert.Throws<ArgumentException>(() => other.Name = "A1");
        Wb.SaveValid();
    }

    [Fact]
    public void Unlist_keeps_cells()
    {
        var table = AddOrders();
        Ws.Range["F1"].Formula = "=SUM(Orders[Price])";

        Assert.Throws<InvalidOperationException>(table.Unlist);
        Ws.Range["F1"].Value = null;
        table.Unlist();

        Assert.Empty(Ws.ListObjects);
        Assert.Equal("Apple", Ws.Range["A2"].Value);
        Wb.SaveValid();
    }

    [Fact]
    public void Table_has_its_own_filter()
    {
        var table = AddOrders();

        table.Range.AutoFilter(1, "Apple");

        Assert.False(Ws.AutoFilterMode);
        Assert.True(Ws.Rows[3].Hidden);
        Assert.False(Ws.Rows[2].Hidden);
        table.AutoFilter!.ShowAllData();
        Assert.False(Ws.Rows[3].Hidden);
    }

    [Fact]
    public void Copied_sheet_uses_its_own_table()
    {
        AddOrders();
        Ws.Range["F1"].Formula = "=SUM(Orders[Price])";

        Ws.Copy(After: Ws);

        Assert.Equal("=SUM(Orders_1[Price])", Wb.ActiveSheet.Range["F1"].Formula);
        Wb.SaveValid();
    }

    private ListObject AddOrders()
    {
        Ws.Range["A1:C4"].Value = new object[,] { { "Product", "Quantity", "Price" }, { "Apple", 1, 2.5 }, { "Pear", 2, 3 }, { "Plum", 3, 4 } };
        var table = Ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, Ws.Range["A1:C4"]);
        table.Name = "Orders";
        return table;
    }
}
