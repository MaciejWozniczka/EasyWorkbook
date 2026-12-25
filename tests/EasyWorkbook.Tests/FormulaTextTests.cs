using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;

namespace EasyWorkbook.Tests;

public class FormulaTextTests
{
    [Theory]
    [InlineData("A1+B2", "B3+C4")]
    [InlineData("$A1+A$1+$A$1", "$A3+B$1+$A$1")]
    [InlineData("SUM(A1:B2)", "SUM(B3:C4)")]
    [InlineData("SUM(A:B)", "SUM(B:C)")]
    [InlineData("SUM(1:2)", "SUM(3:4)")]
    [InlineData("LOG10(A1)", "LOG10(B3)")]
    [InlineData("\"A1 \"\"B2\"\"\"&A1", "\"A1 \"\"B2\"\"\"&B3")]
    [InlineData("'My A1 Sheet'!A1", "'My A1 Sheet'!B3")]
    [InlineData("Data!A1:B2", "Data!B3:C4")]
    [InlineData("'It''s'!A1", "'It''s'!B3")]
    [InlineData("[1]Data!A1", "[1]Data!B3")]
    [InlineData("'[Book 1.xlsx]Data'!A1", "'[Book 1.xlsx]Data'!B3")]
    [InlineData("Jan:Mar!A1", "Jan:Mar!B3")]
    [InlineData("Table1[[#This Row],[A1]]*2", "Table1[[#This Row],[A1]]*2")]
    [InlineData("Table1[A1]", "Table1[A1]")]
    [InlineData("TAX2024_A1+A1", "TAX2024_A1+B3")]
    [InlineData("1.5E+3*A1", "1.5E+3*B3")]
    [InlineData("A1#", "B3#")]
    [InlineData("IF(A1=#N/A,#REF!,TRUE)", "IF(B3=#N/A,#REF!,TRUE)")]
    [InlineData("a1", "B3")]
    [InlineData("XFE1", "XFE1")]
    [InlineData("Żółw!A1+Żółw", "Żółw!B3+Żółw")]
    [InlineData("SUM(A1:INDEX(A:A,5))", "SUM(B3:INDEX(B:B,5))")]
    [InlineData("-A1%", "-B3%")]
    [InlineData("{1,2;3,4}", "{1,2;3,4}")]
    public void Copying_shifts_only_relative_references(string formula, string expected) =>
        Assert.Equal(expected, FormulaText.Shift(formula, 2, 1));

    [Theory]
    [InlineData("[")]
    [InlineData("'")]
    [InlineData("\"")]
    [InlineData("['a")]
    [InlineData("'[a]")]
    public void Malformed_formulas_do_not_slow_the_parser(string fragment)
    {
        var formula = string.Concat(Enumerable.Repeat(fragment, 2_000));
        var elapsed = System.Diagnostics.Stopwatch.StartNew();
        FormulaText.Shift(formula, 1, 1);
        Assert.True(elapsed.Elapsed < TimeSpan.FromSeconds(5), $"{elapsed.Elapsed}");
    }

    [Fact]
    public void Shifting_off_the_sheet_breaks_the_reference() => Assert.Equal("#REF!+B1", FormulaText.Shift("A1+C1", 0, -1));

    [Theory]
    [InlineData("SUM(R[-3]C:R[-1]C)", "SUM(C2:C4)")]
    [InlineData("R1C1*RC[-1]", "$A$1*B5")]
    [InlineData("SUM(C)", "SUM(C:C)")]
    [InlineData("SUM(C1)", "SUM($A:$A)")]
    [InlineData("SUM(R2:R4)", "SUM($2:$4)")]
    [InlineData("SUM(C[1]:C[2])", "SUM(D:E)")]
    [InlineData("Data!RC", "Data!C5")]
    [InlineData("ROUND(RC2,2)", "ROUND($B5,2)")]
    public void Converts_R1C1_both_ways(string r1c1, string a1)
    {
        Assert.Equal(a1, FormulaText.FromR1C1(r1c1, 5, 3));
        Assert.Equal(r1c1, FormulaText.ToR1C1(a1, 5, 3));
    }

    [Theory]
    [InlineData("A5", "A8")]
    [InlineData("A4", "A4")]
    [InlineData("A1:A10", "A1:A13")]
    [InlineData("A5:A6", "A8:A9")]
    [InlineData("A:A", "A:A")]
    [InlineData("4:6", "4:9")]
    public void Inserting_three_rows_at_row_five(string area, string expected) =>
        Assert.Equal(expected, StructuralEdit.Create("S", A1.Parse("5:7"), true, isInsert: true).Apply(A1.Parse(area))?.ToString());

    [Theory]
    [InlineData("A5", null)]
    [InlineData("A8", "A5")]
    [InlineData("A1:A10", "A1:A7")]
    [InlineData("A6:A10", "A5:A7")]
    [InlineData("A1:A6", "A1:A4")]
    public void Deleting_rows_five_to_seven(string area, string? expected) =>
        Assert.Equal(expected, StructuralEdit.Create("S", A1.Parse("5:7"), true, isInsert: false).Apply(A1.Parse(area))?.ToString());

    [Theory]
    [InlineData("XLOOKUP(A1,B:B,C:C)", "_xlfn.XLOOKUP(A1,B:B,C:C)")]
    [InlineData("LET(x,A1,x*2+LAMBDA(y,y+x)(3))+x", "_xlfn.LET(_xlpm.x,A1,_xlpm.x*2+_xlfn.LAMBDA(_xlpm.y,_xlpm.y+_xlpm.x)(3))+x")]
    [InlineData("LET(tekst,\"x,(\",y,{1,2},CONCAT(tekst,y))", "_xlfn.LET(_xlpm.tekst,\"x,(\",_xlpm.y,{1,2},_xlfn.CONCAT(_xlpm.tekst,_xlpm.y))")]
    [InlineData("LET(data,Data!A1:A9,SUM(data))", "_xlfn.LET(_xlpm.data,Data!A1:A9,SUM(_xlpm.data))")]
    [InlineData("LET(orders,Orders[Price],filter,FILTER(orders,1),filter)", "_xlfn.LET(_xlpm.orders,Orders[Price],_xlpm.filter,_xlfn._xlws.FILTER(_xlpm.orders,1),_xlpm.filter)")]
    [InlineData("LET(f,LAMBDA(a,a+1),f(2))", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.a,_xlpm.a+1),_xlpm.f(2))")]
    [InlineData("LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)", "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(1)")]
    [InlineData("SUM(A1#)+COUNT('My data'!$B$2#)", "SUM(_xlfn.ANCHORARRAY(A1))+COUNT(_xlfn.ANCHORARRAY('My data'!$B$2))")]
    [InlineData("DAYS+GAMMA(2)", "DAYS+_xlfn.GAMMA(2)")]
    [InlineData("_xlfn.NEWFUNCTION(A1)+_xlfn.IFS(A1,1)", "_xlfn.NEWFUNCTION(A1)+_xlfn.IFS(A1,1)")]
    [InlineData("FILTER(A:A,B:B=\"IFS(\")", "_xlfn._xlws.FILTER(A:A,B:B=\"IFS(\")")]
    [InlineData("SUMIFS(A:A,B:B,1)", "SUMIFS(A:A,B:B,1)")]
    public void Newer_functions_are_prefixed_only_in_the_file(string formula, string stored)
    {
        Assert.Equal(stored, FutureFunctions.AddPrefixes(formula));
        Assert.Equal(formula, FutureFunctions.RemovePrefixes(stored));
    }

    [Theory]
    [InlineData(1, "A")]
    [InlineData(26, "Z")]
    [InlineData(27, "AA")]
    [InlineData(702, "ZZ")]
    [InlineData(703, "AAA")]
    [InlineData(16384, "XFD")]
    public void Column_names(int number, string name)
    {
        Assert.Equal(name, A1.ColumnName(number));
        Assert.Equal(number, A1.ParseColumn(name));
    }

    [Theory]
    [InlineData("SUM(A1;B1)", "commas")]
    [InlineData("SUM(A1", "'(' is not closed")]
    [InlineData("SUM(A1))", "no matching")]
    [InlineData("{1,2)", "no matching")]
    [InlineData("A1&\"x", "quotation mark")]
    [InlineData("A1+", "operator")]
    [InlineData("== Title ==", "operator")]
    [InlineData(" ", "operator")]
    public void Broken_formulas_are_rejected(string formula, string reason) =>
        Assert.Contains(reason, Assert.Throws<ArgumentException>(() => FormulaText.Check(formula)).Message);

    [Theory]
    [InlineData("SUM({1;2},A1)")]
    [InlineData("-A1%")]
    [InlineData("\"a;)\"&'It''s (1;2)'!A1")]
    [InlineData("SUM(Orders[[#This Row],[a;(b']]])")]
    [InlineData("#REF!+SUM(A1#)")]
    [InlineData("NOW()")]
    [InlineData("IF(A1=\"\",,1)")]
    [InlineData("@A1:A5 B1:B5")]
    public void Correct_formulas_are_accepted(string formula) => FormulaText.Check(formula);
}
