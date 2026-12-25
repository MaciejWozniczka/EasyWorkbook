using System.Drawing;

namespace EasyWorkbook.Samples;

/// <summary>Stage 5: macros in a module, a class, a sheet and the workbook, and a button that runs one of them.</summary>
internal static class MacrosSample
{
    public static void Create(string path)
    {
        using var app = new Application();
        var wb = app.Workbooks.Add();
        var ws = wb.Worksheets[1];
        ws.Name = "Costs";
        ws.Range["A1:B4"].Value = new object[,] { { "Item", "Cost" }, { "Concrete", 1200 }, { "Steel", 3400 }, { "Labor", 2100 } };
        ws.Range["A1:B1"].Font.Bold = true;

        AddCode(wb);
        AddButton(ws);
        wb.SaveAs(path);
    }

    private static void AddCode(Workbook wb)
    {
        var components = wb.VBProject.VBComponents;
        var module = components.Add(vbext_ComponentType.vbext_ct_StdModule);
        module.Name = "Tools";
        module.CodeModule.AddFromString("""
            Option Explicit

            ' Sums the costs with the class Counter.
            Public Sub ShowTotal()
                Dim costs As New Counter
                Dim cell As Range
                For Each cell In Worksheets("Costs").Range("B2:B4")
                    costs.Add cell.Value
                Next cell
                MsgBox "Suma kosztów: " & Format(costs.Total, "#,##0"), vbInformation, "EasyWorkbook"
            End Sub
            """);

        var type = components.Add(vbext_ComponentType.vbext_ct_ClassModule);
        type.Name = "Counter";
        type.CodeModule.AddFromString("""
            Option Explicit

            Private sum As Double

            Public Sub Add(ByVal amount As Double)
                sum = sum + amount
            End Sub

            Public Property Get Total() As Double
                Total = sum
            End Property
            """);

        components["ThisWorkbook"].CodeModule.AddFromString("""
            Private Sub Workbook_Open()
                Worksheets("Costs").Range("D1").Value = "Opened " & Format(Now, "yyyy-mm-dd hh:nn")
            End Sub
            """);
        components["Sheet1"].CodeModule.AddFromString("""
            Private Sub Worksheet_Change(ByVal Target As Range)
                If Not Intersect(Target, Me.Range("B2:B4")) Is Nothing Then Me.Range("D2").Value = "Costs were changed"
            End Sub
            """);
    }

    private static void AddButton(Worksheet ws)
    {
        var button = ws.Shapes.AddShape(MsoAutoShapeType.msoShapeRoundedRectangle, ws.Range["D4"].Left, ws.Range["D4"].Top, 130, 32);
        button.Name = "Total button";
        button.TextFrame2.TextRange.Text = "Show total";
        button.TextFrame2.TextRange.Font.Bold = true;
        button.Fill.ForeColor.RGB = Color.SeaGreen;
        button.Line.Visible = false;
        button.OnAction = "ShowTotal";
    }
}
