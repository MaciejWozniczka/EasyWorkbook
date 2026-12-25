using System.Drawing;

namespace EasyWorkbook.Tests;

public class RuleTests : SheetTest
{
    [Fact]
    public void Condition_on_a_value_keeps_its_look()
    {
        var condition = Ws.Range["A1:A10"].FormatConditions.Add(
            XlFormatConditionType.xlCellValue, XlFormatConditionOperator.xlBetween, 5, "=$B$1");
        condition.Interior.Color = Color.Yellow;
        condition.Font.Color = Color.Red;
        condition.Borders[XlBordersIndex.xlEdgeBottom].LineStyle = XlLineStyle.xlContinuous;
        condition.NumberFormat = "0.0";

        var read = (FormatCondition)Wb.Reopen().Worksheets[1].Range["A3"].FormatConditions[1];

        Assert.Equal(XlFormatConditionType.xlCellValue, read.Type);
        Assert.Equal("5", read.Formula1);
        Assert.Equal("=$B$1", read.Formula2);
        Assert.Equal(Color.Yellow.ToArgb(), read.Interior.Color!.Value.ToArgb());
        Assert.Equal(Color.Red.ToArgb(), read.Font.Color!.Value.ToArgb());
        Assert.Equal("0.0", read.NumberFormat);
    }

    [Fact]
    public void Solid_fill_of_a_condition_is_stored_as_background()
    {
        Ws.Range["A1"].FormatConditions.Add(XlFormatConditionType.xlExpression, Formula1: "=TRUE").Interior.Color = Color.Yellow;

        var fill = Wb.StyleRegistry.Stylesheet.DifferentialFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.DifferentialFormat>().Last().Fill!;

        Assert.Equal("FFFFFF00", fill.PatternFill!.BackgroundColor!.Rgb!.Value);
        Assert.Null(fill.PatternFill.ForegroundColor);
    }

    [Theory]
    [InlineData(XlContainsOperator.xlContains, "NOT(ISERROR(SEARCH(\"a\"\"b\",B2)))")]
    [InlineData(XlContainsOperator.xlBeginsWith, "LEFT(B2,LEN(\"a\"\"b\"))=\"a\"\"b\"")]
    public void Text_conditions_have_formulas(XlContainsOperator comparison, string formula)
    {
        var condition = Ws.Range["B2:C3"].FormatConditions.Add(XlFormatConditionType.xlTextString, String: "a\"b", TextOperator: comparison);

        Assert.Equal("=" + formula, condition.Formula1);
        Wb.SaveValid();
    }

    [Fact]
    public void All_kinds_of_conditions_are_valid()
    {
        var range = Ws.Range["A1:A20"];
        var scale = range.FormatConditions.AddColorScale(3);
        scale.ColorScaleCriteria[2].Modify(XlConditionValueTypes.xlConditionValueNumber, 10);
        scale.ColorScaleCriteria[1].FormatColor.Color = Color.White;
        range.FormatConditions.AddDatabar().BarColor.Color = Color.Orange;
        var icons = range.FormatConditions.AddIconSetCondition();
        icons.IconSet = XlIconSet.xl5Arrows;
        icons.ReverseOrder = true;
        var top = range.FormatConditions.AddTop10();
        top.Rank = 3;
        top.TopBottom = XlTopBottom.xlTop10Bottom;
        top.Font.Bold = true;
        range.FormatConditions.AddAboveAverage().AboveBelow = XlAboveBelow.xlBelowAverage;
        range.FormatConditions.AddUniqueValues().DupeUnique = XlDupeUnique.xlUnique;
        range.FormatConditions.Add(XlFormatConditionType.xlBlanksCondition).StopIfTrue = true;
        range.FormatConditions.Add(XlFormatConditionType.xlErrorsCondition);

        var read = Wb.Reopen().Worksheets[1].Range["A1"].FormatConditions;

        Assert.Equal(8, read.Count);
        Assert.Equal(5, ((IconSetCondition)read[3]).IconCriteria.Count);
        Assert.Equal("40", ((IconSetCondition)read[3]).IconCriteria[3].Value);
        read[8].SetFirstPriority();
        Assert.Equal(XlFormatConditionType.xlErrorsCondition, read[1].Type);
        Assert.Equal([1, 2, 3, 4, 5, 6, 7, 8], read.Select(item => item.Priority));
    }

    [Fact]
    public void Deleting_conditions_of_a_part_keeps_the_rest()
    {
        Ws.Range["A1:C10"].FormatConditions.AddDatabar();
        Ws.Range["B5"].FormatConditions.Delete();

        Assert.Empty(Ws.Range["B5"].FormatConditions);
        Assert.Equal(29, Ws.Range["A1"].FormatConditions[1].AppliesTo.CountLarge);
        Ws.Cells.FormatConditions.Delete();
        Assert.Empty(Ws.Cells.FormatConditions);
        Wb.SaveValid();
    }

    [Fact]
    public void Validation_survives_saving()
    {
        var list = Ws.Range["A1:A5"].Validation;
        list.Add(XlDVType.xlValidateList, Formula1: "Red,Green,\"Blue\"");
        list.InputTitle = "Color";
        list.ErrorMessage = "Pick a color";
        Ws.Range["B1"].Validation.Add(
            XlDVType.xlValidateDate, XlDVAlertStyle.xlValidAlertWarning, XlFormatConditionOperator.xlGreaterEqual, new DateTime(2026, 1, 1));
        Ws.Range["C1"].Validation.Add(XlDVType.xlValidateCustom, Formula1: "=C1>B1");

        var ws = Wb.Reopen().Worksheets[1];

        Assert.Equal("Red,Green,\"Blue\"", ws.Range["A5"].Validation.Formula1);
        Assert.Equal("Color", ws.Range["A5"].Validation.InputTitle);
        Assert.True(ws.Range["A5"].Validation.InCellDropdown);
        Assert.Equal("46023", ws.Range["B1"].Validation.Formula1);
        Assert.Equal(XlDVAlertStyle.xlValidAlertWarning, ws.Range["B1"].Validation.AlertStyle);
        Assert.Equal("=C1>B1", ws.Range["C1"].Validation.Formula1);
        Assert.Null(ws.Range["D1"].Validation.Type);
    }

    [Fact]
    public void Validation_must_be_deleted_before_adding()
    {
        Ws.Range["A1:A5"].Validation.Add(XlDVType.xlValidateWholeNumber, Formula1: 1, Formula2: 10);

        Assert.Throws<InvalidOperationException>(() => Ws.Range["A3"].Validation.Add(XlDVType.xlValidateList, Formula1: "a,b"));
        Ws.Range["A3"].Validation.Delete();
        Ws.Range["A3"].Validation.Add(XlDVType.xlValidateList, Formula1: "a,b");
        Assert.Equal(XlDVType.xlValidateWholeNumber, Ws.Range["A4"].Validation.Type);
        Ws.Range["A4"].Validation.ErrorTitle = "Only here";
        Assert.Equal(string.Empty, Ws.Range["A5"].Validation.ErrorTitle);
        Wb.SaveValid();
    }

    [Fact]
    public void Filter_hides_rows_that_do_not_match()
    {
        FillPeople();

        Ws.Range["A1:B6"].AutoFilter(Field: 1, Criteria1: "A*");
        Assert.Equal([2, 4, 6], VisibleRows());

        Ws.Range["A1"].AutoFilter(2, ">20", XlAutoFilterOperator.xlAnd, "<=40");
        Assert.Equal([4], VisibleRows());

        Ws.Range["A1"].AutoFilter(Field: 1);
        Assert.Equal([3, 4], VisibleRows());
        Assert.True(Ws.FilterMode);

        Wb.SaveValid();
        Ws.ShowAllData();
        Assert.Equal([2, 3, 4, 5, 6], VisibleRows());
        Ws.AutoFilterMode = false;
        Assert.Null(Ws.AutoFilter);
    }

    [Theory]
    [InlineData("<>", XlAutoFilterOperator.xlAnd, new[] { 2, 3, 4, 5 })]
    [InlineData("=", XlAutoFilterOperator.xlAnd, new[] { 6 })]
    [InlineData("30", XlAutoFilterOperator.xlAnd, new[] { 3 })]
    [InlineData(2, XlAutoFilterOperator.xlTop10Items, new[] { 4, 5 })]
    [InlineData(1, XlAutoFilterOperator.xlBottom10Items, new[] { 2 })]
    [InlineData(new[] { "10", "50" }, XlAutoFilterOperator.xlFilterValues, new[] { 2, 5 })]
    public void Filter_criteria_work_as_in_Excel(object criteria, XlAutoFilterOperator combination, int[] visible)
    {
        FillPeople();

        Ws.Range["A1"].AutoFilter(2, criteria, combination);

        Assert.Equal(visible, VisibleRows());
        Wb.SaveValid();
    }

    private void FillPeople() => Ws.Range["A1:B6"].Value = new object?[,]
    {
        { "Name", "Age" }, { "Adam", 10 }, { "Bob", 30 }, { "alice", 40 }, { "Eve", 50 }, { "Ann", null },
    };

    private int[] VisibleRows() => Enumerable.Range(2, 5).Where(row => Ws.Rows[row].Hidden == false).ToArray();
}
