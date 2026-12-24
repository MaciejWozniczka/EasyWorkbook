using System.Drawing;

namespace EasyWorkbook.Tests;

public class FormattingTests : SheetTest
{
    [Fact]
    public void Font_and_fill_survive_saving()
    {
        var range = Ws.Range["A1:B2"];
        range.Font.Bold = true;
        range.Font.Size = 14;
        range.Font.Name = "Arial";
        range.Font.Color = Color.Red;
        range.Font.Underline = XlUnderlineStyle.xlUnderlineStyleDouble;
        range.Interior.Color = Color.FromArgb(0xDD, 0xEE, 0xFF);

        var cell = Wb.Reopen().Worksheets[1].Range["B2"];

        Assert.True(cell.Font.Bold);
        Assert.Equal(14, cell.Font.Size);
        Assert.Equal("Arial", cell.Font.Name);
        Assert.Equal(Color.Red.ToArgb(), cell.Font.Color!.Value.ToArgb());
        Assert.Equal(XlUnderlineStyle.xlUnderlineStyleDouble, cell.Font.Underline);
        Assert.Equal(Color.FromArgb(0xDD, 0xEE, 0xFF).ToArgb(), cell.Interior.Color!.Value.ToArgb());
        Assert.Equal(XlPattern.xlPatternSolid, cell.Interior.Pattern);
    }

    [Fact]
    public void Property_is_null_when_cells_differ()
    {
        Ws.Range["A1"].Font.Bold = true;

        Assert.Null(Ws.Range["A1:A2"].Font.Bold);
        Assert.False(Ws.Range["A2"].Font.Bold);
    }

    [Fact]
    public void Equal_formats_are_stored_once()
    {
        for (var row = 1; row <= 50; row++)
        {
            Ws.Cells[row, 1].Font.Bold = true;
            Ws.Cells[row, 1].NumberFormat = "0.000";
        }

        Assert.Equal(3, Wb.StyleRegistry.Stylesheet.CellFormats!.ChildElements.Count);
        Assert.Equal(2, Wb.StyleRegistry.Stylesheet.Fonts!.ChildElements.Count);
    }

    [Fact]
    public void Column_format_applies_to_existing_and_new_cells()
    {
        Ws.Range["B2"].Value = 1;
        Ws.Rows[5].Font.Italic = true;
        Ws.Columns["B"].NumberFormat = "0.00";
        Ws.Range["B9"].Value = 2;

        Assert.Equal("0.00", Ws.Range["B2"].NumberFormat);
        Assert.Equal("0.00", Ws.Range["B5"].NumberFormat);
        Assert.True(Ws.Range["B5"].Font.Italic);
        Assert.Equal("0.00", Ws.Range["B9"].NumberFormat);
        Assert.Equal("0.00", Ws.Columns["B"].NumberFormat);
        Assert.Equal("General", Ws.Range["C9"].NumberFormat);
    }

    [Theory]
    [InlineData("#,##0.00 zł", "#,##0.00 \"zł\"")]
    [InlineData("0 \"kg\"", "0 \"kg\"")]
    [InlineData("0 kg;[Red]-0 kg", "0 \"kg\";[Red]-0 \"kg\"")]
    [InlineData("yyyy-mm-dd hh:mm AM/PM", "yyyy-mm-dd hh:mm AM/PM")]
    [InlineData("yyyy-mm-ddThh:mm", "yyyy-mm-dd\"T\"hh:mm")]
    [InlineData("General", "General")]
    [InlineData("0.00E+00", "0.00E+00")]
    public void Words_in_number_formats_are_quoted(string code, string stored)
    {
        Ws.Range["A1"].NumberFormat = code;

        Assert.Equal(stored, Ws.Range["A1"].NumberFormat);
    }

    [Fact]
    public void Borders_cover_edges_and_inside()
    {
        var range = Ws.Range["B2:D4"];
        range.Borders.LineStyle = XlLineStyle.xlContinuous;
        range.Borders[XlBordersIndex.xlEdgeBottom].Weight = XlBorderWeight.xlThick;

        Assert.Equal(XlLineStyle.xlContinuous, Ws.Range["C3"].Borders[XlBordersIndex.xlEdgeLeft].LineStyle);
        Assert.Equal(XlBorderWeight.xlThick, Ws.Range["C4"].Borders[XlBordersIndex.xlEdgeBottom].Weight);
        Assert.Equal(XlBorderWeight.xlThin, Ws.Range["C3"].Borders[XlBordersIndex.xlEdgeBottom].Weight);
        Assert.Equal(XlLineStyle.xlLineStyleNone, Ws.Range["E3"].Borders[XlBordersIndex.xlEdgeRight].LineStyle);
        Wb.SaveValid();
    }

    [Fact]
    public void Alignment_survives_saving()
    {
        var range = Ws.Range["A1"];
        range.HorizontalAlignment = XlHAlign.xlHAlignCenter;
        range.VerticalAlignment = XlVAlign.xlVAlignTop;
        range.WrapText = true;
        range.Orientation = -45;
        range.Locked = false;

        var cell = Wb.Reopen().Worksheets[1].Range["A1"];

        Assert.Equal(XlHAlign.xlHAlignCenter, cell.HorizontalAlignment);
        Assert.Equal(XlVAlign.xlVAlignTop, cell.VerticalAlignment);
        Assert.True(cell.WrapText);
        Assert.Equal(-45, cell.Orientation);
        Assert.False(cell.Locked);
    }

    [Fact]
    public void Built_in_styles_are_available_by_name()
    {
        Ws.Range["A1"].Style = "Good";
        Ws.Range["A2"].Style = "heading 1";
        Wb.Styles.Add("Mine").Font.Bold = true;
        Ws.Range["A3"].Style = "Mine";

        var ws = Wb.Reopen().Worksheets[1];

        Assert.Equal("Good", ws.Range["A1"].Style);
        Assert.Equal(Color.FromArgb(0xC6, 0xEF, 0xCE).ToArgb(), ws.Range["A1"].Interior.Color!.Value.ToArgb());
        Assert.Equal("Heading 1", ws.Range["A2"].Style);
        Assert.True(ws.Range["A3"].Font.Bold);
        Assert.Throws<KeyNotFoundException>(() => ws.Range["A1"].Style = "Missing");
    }

    [Fact]
    public void Merge_keeps_only_the_first_value()
    {
        Ws.Range["A1:C2"].Value = "x";
        Ws.Range["A1:C2"].Merge();

        Assert.True(Ws.Range["B2"].MergeCells);
        Assert.Equal("$A$1:$C$2", Ws.Range["B2"].MergeArea.Address);
        Assert.Null(Ws.Range["B2"].Value);

        Ws.Range["C2"].UnMerge();
        Assert.False(Ws.Range["A1"].MergeCells);
        Wb.SaveValid();
    }

    [Fact]
    public void Merge_across_merges_each_row()
    {
        Ws.Range["A1:C3"].Merge(Across: true);

        Assert.Equal("$A$2:$C$2", Ws.Range["A2"].MergeArea.Address);
    }

    [Theory]
    [InlineData(8.43)]
    [InlineData(20)]
    [InlineData(0.5)]
    public void Column_width_is_read_as_set(double width)
    {
        Ws.Columns["B:C"].ColumnWidth = width;

        Assert.Equal(width, Wb.Reopen().Worksheets[1].Range["C1"].ColumnWidth!.Value, 1);
        Assert.Equal(8.43, Ws.Range["D1"].ColumnWidth);
    }

    [Fact]
    public void Sizes_add_up_to_positions()
    {
        Ws.Rows[1].RowHeight = 30;
        Ws.Rows[2].Hidden = true;
        Ws.Columns["A"].ColumnWidth = 20;

        Assert.Equal(30, Ws.Range["A3"].Top);
        Assert.Equal(45, Ws.Range["A1:A3"].Height);
        Assert.Equal(108.75, Ws.Range["B1"].Left);
        Assert.Equal(48, Ws.Range["B1"].Width);
        Assert.Null(Ws.Range["A1:A3"].RowHeight);
        Assert.True(Wb.Reopen().Worksheets[1].Rows[2].Hidden);
    }

    [Fact]
    public void Hiding_requires_entire_rows_or_columns()
    {
        Assert.Throws<InvalidOperationException>(() => Ws.Range["A1"].Hidden = true);

        Ws.Range["C1"].EntireColumn.Hidden = true;
        Assert.Equal(0, Ws.Range["C1"].ColumnWidth);
        Ws.Range["C1"].EntireColumn.Hidden = false;
        Assert.Equal(8.43, Ws.Range["C1"].ColumnWidth);
    }

    [Fact]
    public void AutoFit_follows_the_longest_text()
    {
        Ws.Range["A1"].Value = "A rather long piece of text";
        Ws.Range["B1"].Value = "x";
        Ws.Columns["A:B"].AutoFit();
        Ws.Range["C1"].Value = "First line\nSecond line";
        Ws.Range["C1"].WrapText = true;
        Ws.Range["C1"].ColumnWidth = 15;
        Ws.Rows[1].AutoFit();

        Assert.InRange(Ws.Range["A1"].ColumnWidth!.Value, 21, 28);
        Assert.InRange(Ws.Range["B1"].ColumnWidth!.Value, 0.5, 2);
        Assert.Equal(30, Ws.Range["A1"].RowHeight);
        Assert.Throws<InvalidOperationException>(() => Ws.Range["A1"].AutoFit());
    }

    [Fact]
    public void Groups_can_be_nested()
    {
        Ws.Rows["2:9"].Group();
        Ws.Rows["3:4"].Group();
        Ws.Columns["B:C"].Group();

        var ws = Wb.Reopen().Worksheets[1];

        Assert.Equal(3, ws.Rows[3].OutlineLevel);
        Assert.Equal(2, ws.Rows[9].OutlineLevel);
        Assert.Equal(2, ws.Columns["C"].OutlineLevel);
        ws.Rows["2:9"].Ungroup();
        Assert.Equal(2, ws.Rows[3].OutlineLevel);
        Assert.Equal(1, ws.Rows[2].OutlineLevel);
    }

    [Fact]
    public void Window_freezes_panes()
    {
        App.ActiveWindow.SplitRow = 1;
        App.ActiveWindow.SplitColumn = 2;
        App.ActiveWindow.FreezePanes = true;
        App.ActiveWindow.Zoom = 85;
        App.ActiveWindow.DisplayGridlines = false;

        Wb.Reopen().Activate();

        Assert.True(App.ActiveWindow.FreezePanes);
        Assert.Equal(1, App.ActiveWindow.SplitRow);
        Assert.Equal(2, App.ActiveWindow.SplitColumn);
        Assert.Equal(85, App.ActiveWindow.Zoom);
        Assert.False(App.ActiveWindow.DisplayGridlines);
        App.ActiveWindow.FreezePanes = false;
        Assert.Equal(0, App.ActiveWindow.SplitRow);
    }

    [Fact]
    public void FreezePanes_uses_the_selected_cell()
    {
        Ws.Range["B3"].Select();
        App.ActiveWindow.FreezePanes = true;

        Assert.Equal(2, App.ActiveWindow.SplitRow);
        Assert.Equal(1, App.ActiveWindow.SplitColumn);
        Wb.SaveValid();
    }

    [Fact]
    public void Page_setup_survives_saving()
    {
        Ws.Name = "Print me";
        var setup = Ws.PageSetup;
        setup.Orientation = XlPageOrientation.xlLandscape;
        setup.PaperSize = XlPaperSize.xlPaperA4;
        setup.FitToPagesWide = 1;
        setup.FitToPagesTall = null;
        setup.PrintArea = "A1:D50";
        setup.PrintTitleRows = "$1:$2";
        setup.PrintTitleColumns = "$A:$A";
        setup.LeftMargin = 36;
        setup.CenterHeader = "Report &A";
        setup.RightFooter = "&P / &N";
        setup.CenterHorizontally = true;
        Ws.Tab.Color = Color.Green;

        var ws = Wb.Reopen().Worksheets[1];
        setup = ws.PageSetup;

        Assert.Equal(XlPageOrientation.xlLandscape, setup.Orientation);
        Assert.Equal(XlPaperSize.xlPaperA4, setup.PaperSize);
        Assert.Null(setup.Zoom);
        Assert.Equal(1, setup.FitToPagesWide);
        Assert.Null(setup.FitToPagesTall);
        Assert.Equal("$A$1:$D$50", setup.PrintArea);
        Assert.Equal("$1:$2", setup.PrintTitleRows);
        Assert.Equal("$A:$A", setup.PrintTitleColumns);
        Assert.Equal(36, setup.LeftMargin, 6);
        Assert.Equal("Report &A", setup.CenterHeader);
        Assert.Equal(string.Empty, setup.LeftHeader);
        Assert.Equal("&P / &N", setup.RightFooter);
        Assert.True(setup.CenterHorizontally);
        Assert.Equal(Color.Green.ToArgb(), ws.Tab.Color!.Value.ToArgb());
        setup.PrintArea = string.Empty;
        Assert.Equal(string.Empty, setup.PrintArea);
    }

    [Fact]
    public void Protection_needs_the_right_password()
    {
        Ws.Protect("secret", AllowSorting: true);
        Wb.Protect("other", Structure: true);

        var wb = Wb.Reopen();
        var ws = wb.Worksheets[1];

        Assert.True(ws.ProtectContents);
        Assert.True(wb.ProtectStructure);
        Assert.Throws<UnauthorizedAccessException>(() => ws.Unprotect("wrong"));
        Assert.Throws<UnauthorizedAccessException>(() => wb.Unprotect());
        ws.Unprotect("secret");
        wb.Unprotect("other");
        Assert.False(ws.ProtectContents);
        Assert.False(wb.ProtectStructure);
    }

    [Fact]
    public void Hyperlinks_can_point_outside_and_inside()
    {
        Ws.Hyperlinks.Add(Ws.Range["A1"], "https://example.com/?a=1", ScreenTip: "Tip", TextToDisplay: "Example");
        Ws.Hyperlinks.Add(Ws.Range["A2"], "", SubAddress: "Sheet1!B5");

        var ws = Wb.Reopen().Worksheets[1];

        Assert.Equal(2, ws.Hyperlinks.Count);
        Assert.Equal("https://example.com/?a=1", ws.Range["A1"].Hyperlinks[1].Address);
        Assert.Equal("Example", ws.Range["A1"].Value);
        Assert.Equal("Sheet1!B5", ws.Range["A2"].Hyperlinks[1].SubAddress);
        Assert.Equal("Hyperlink", ws.Range["A2"].Style);
        ws.Range["A1"].Hyperlinks.Delete();
        Assert.Single(ws.Hyperlinks);
        Assert.Empty(ws.Part.HyperlinkRelationships);
    }

    [Fact]
    public void Comments_can_be_added_moved_and_deleted()
    {
        Ws.Range["B2"].AddComment("First\nline");
        Ws.Range["C5"].AddComment("Second");
        Ws.Rows[1].Insert();

        var ws = Wb.Reopen().Worksheets[1];

        Assert.Equal("First\nline", ws.Range["B3"].Comment!.Text);
        Assert.Throws<InvalidOperationException>(() => ws.Range["B3"].AddComment("Again"));
        ws.Range["B3"].Comment!.Delete();
        Assert.Null(ws.Range["B3"].Comment);
        Assert.Single(ws.Comments);
        ws.Parent.SaveValid();
    }

    [Fact]
    public void Copy_brings_merged_cells_and_rules()
    {
        Ws.Range["A1:B1"].Merge();
        Ws.Range["A2"].Validation.Add(XlDVType.xlValidateList, Formula1: "Yes,No");
        Ws.Range["A2"].FormatConditions.Add(XlFormatConditionType.xlExpression, Formula1: "=$C2>5").Font.Bold = true;
        var other = Wb.Worksheets.Add();

        Ws.Range["A1:B2"].Copy(other.Range["D4"]);
        Ws.Range["A2"].Copy(Ws.Range["A3:A10"]);

        Assert.Equal("$D$4:$E$4", other.Range["D4"].MergeArea.Address);
        Assert.Equal("Yes,No", other.Range["D5"].Validation.Formula1);
        Assert.Equal("=$C5>5", ((FormatCondition)other.Range["D5"].FormatConditions[1]).Formula1);
        Assert.Equal("$A$2:$A$10", Ws.Range["A5"].FormatConditions[1].AppliesTo.Address);
        Wb.SaveValid();
    }
}
