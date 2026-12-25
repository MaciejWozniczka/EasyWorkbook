using System.Text;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Macros;
using OpenMcdf;

namespace EasyWorkbook.Tests;

public class MacroTests : SheetTest
{
    private const string Hello = "Sub Hello()\n    MsgBox \"Hello\"\nEnd Sub";

    [Fact]
    public void New_project_is_read_back()
    {
        var module = AddModule(Hello);
        module.Name = "Tools";
        Wb.VBProject.VBComponents["ThisWorkbook"].CodeModule.AddFromString("Private Sub Workbook_Open()\nEnd Sub");
        Wb.VBProject.VBComponents.Add(vbext_ComponentType.vbext_ct_ClassModule);
        Wb.VBProject.Name = "Costs";

        var read = ReopenWithMacros();

        Assert.Equal("Costs", read.VBProject.Name);
        Assert.Equal(["ThisWorkbook", "Sheet1", "Tools", "Class1"], read.VBProject.VBComponents.Select(item => item.Name));
        Assert.Equal(
            [vbext_ComponentType.vbext_ct_Document, vbext_ComponentType.vbext_ct_Document, vbext_ComponentType.vbext_ct_StdModule, vbext_ComponentType.vbext_ct_ClassModule],
            read.VBProject.VBComponents.Select(item => item.Type));
        Assert.Equal("Sub Hello()\r\n    MsgBox \"Hello\"\r\nEnd Sub", read.VBProject.VBComponents["Tools"].CodeModule.Lines[1, 100]);
        Assert.Equal(2, read.VBProject.VBComponents["ThisWorkbook"].CodeModule.CountOfLines);
        Assert.Equal("Sheet1", read.Worksheets[1].CodeName);
        Assert.Equal(vbext_ProjectProtection.vbext_pp_none, read.VBProject.Protection);
    }

    [Fact]
    public void Macros_need_a_format_that_allows_them()
    {
        Assert.False(Wb.HasVBProject);
        _ = Wb.VBProject.VBComponents.Count;
        Assert.False(Wb.HasVBProject);
        AddModule(Hello);
        Assert.True(Wb.HasVBProject);

        Assert.Throws<InvalidOperationException>(() => Wb.SaveAs(new MemoryStream()));
        Wb.SaveAs(new MemoryStream(), XlFileFormat.xlOpenXMLWorkbook);
        Assert.False(Wb.HasVBProject);
        Wb.SaveValid();
    }

    [Fact]
    public void Lines_are_inserted_replaced_and_deleted()
    {
        var code = AddModule(Hello).CodeModule;
        code.InsertLines(1, "Option Explicit");
        code.AddFromString("Dim total As Double");
        code.InsertLines(100, "Sub Last()\nEnd Sub");
        code.ReplaceLine(4, "    Debug.Print total");
        Assert.Equal(2, code.CountOfDeclarationLines);
        code.DeleteLines(2);

        Assert.Equal("Option Explicit\r\nSub Hello()\r\n    Debug.Print total\r\nEnd Sub\r\nSub Last()\r\nEnd Sub", code.Lines[1, code.CountOfLines]);
        Assert.Throws<ArgumentOutOfRangeException>(() => code.DeleteLines(6, 2));
        Assert.Throws<ArgumentOutOfRangeException>(() => code.ReplaceLine(0, string.Empty));
        Assert.Throws<ArgumentOutOfRangeException>(() => code.InsertLines(0, string.Empty));
    }

    [Fact]
    public void Module_is_exported_and_imported()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var file = Path.Combine(folder.FullName, "Tools.bas");
            File.WriteAllText(file, "Attribute VB_Name = \"Tools\"\r\nSub Run()\r\nAttribute Run.VB_ProcData.VB_Invoke_Func = \"k\\n14\"\r\n    ' zażółć\r\nEnd Sub\r\n");
            var components = Wb.VBProject.VBComponents;
            var module = components.Import(file);
            Assert.Equal("Tools", module.Name);
            Assert.Equal("Tools1", components.Import(file).Name);
            Assert.Equal("Sub Run()\r\n    ' zażółć\r\nEnd Sub", module.CodeModule.Lines[1, 10]);

            _ = SaveWithMacros();
            var copy = Path.Combine(folder.FullName, "Copy.bas");
            module.Export(copy);
            Assert.Contains("Attribute Run.VB_ProcData", File.ReadAllText(copy, Encoding.Latin1));
            Assert.Equal(module.CodeModule.Lines[1, 10], components.Import(copy).CodeModule.Lines[1, 10]);

            var type = components.Add(vbext_ComponentType.vbext_ct_ClassModule);
            type.CodeModule.AddFromString("Public Name As String");
            var typeFile = Path.Combine(folder.FullName, "Class1.cls");
            type.Export(typeFile);
            Assert.StartsWith("VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\nAttribute VB_Name = \"Class1\"\r\n", File.ReadAllText(typeFile));
            components.Remove(type);
            var imported = components.Import(typeFile);
            Assert.Equal(vbext_ComponentType.vbext_ct_ClassModule, imported.Type);
            Assert.Equal("Public Name As String", imported.CodeModule.Lines[1, 10]);
            Assert.Contains("0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}", imported.Module.Source);
            Assert.Equal("Sub Run()\r\n    ' zażółć\r\nEnd Sub", ReopenWithMacros().VBProject.VBComponents["Tools"].CodeModule.Lines[1, 10]);
        }
        finally
        {
            folder.Delete(recursive: true);
        }
    }

    [Fact]
    public void Attribute_follows_its_procedure()
    {
        var (module, _) = VbaModule.Parse("Attribute VB_Name = \"M\"\nSub A()\nAttribute A.VB_Description = \"x\"\nEnd Sub\nSub B()\nEnd Sub");

        module.Replace(1, "Public Sub A()");
        Assert.Contains("Public Sub A()\r\nAttribute A.VB_Description", module.Source);
        module.Delete(1, 1);
        Assert.DoesNotContain("VB_Description", module.Source);
        Assert.Equal(["End Sub", "Sub B()", "End Sub"], module.Code);
    }

    [Theory]
    [InlineData("łączna ąęć")]
    [InlineData("Сумма")]
    [InlineData("naïve Größe")]
    public void Code_page_fits_the_code(string text)
    {
        AddModule($"' {text}");

        Assert.Equal($"' {text}", ReopenWithMacros().VBProject.VBComponents["Module1"].CodeModule.Lines[1, 1]);
    }

    [Fact]
    public void Characters_from_many_code_pages_are_refused()
    {
        AddModule("' ąж");

        Assert.Throws<InvalidOperationException>(ReopenWithMacros);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(3000)]
    [InlineData(4095)]
    [InlineData(100_000)]
    public void Code_that_does_not_compress_is_kept(int length)
    {
        var random = new Random(1);
        var code = "'" + string.Concat(Enumerable.Range(0, length).Select(_ => (char)random.Next(33, 127)));
        AddModule(code);

        Assert.Equal(code, ReopenWithMacros().VBProject.VBComponents["Module1"].CodeModule.Lines[1, 1]);
    }

    [Fact]
    public void Sheets_and_their_modules_are_kept_together()
    {
        AddModule(Hello);
        Ws.Parent.VBProject.VBComponents["Sheet1"].CodeModule.AddFromString("Private Sub Worksheet_Activate()\nEnd Sub");
        Ws.Copy(After: Ws);
        var added = Wb.Worksheets.Add();
        Assert.Equal(["ThisWorkbook", "Sheet1", "Module1", "Sheet2", "Sheet3"], Wb.VBProject.VBComponents.Select(item => item.Name).Order(Comparer<string>.Create((a, b) => Rank(a).CompareTo(Rank(b)))));
        Assert.Equal(2, Wb.VBProject.VBComponents[Wb.Worksheets["Sheet1 (2)"].CodeName].CodeModule.CountOfLines);

        Wb.VBProject.VBComponents[added.CodeName].Name = "Extra";
        Assert.Equal("Extra", added.CodeName);
        added.Delete();
        Assert.Null(Wb.VBProject.VBComponents.Find("Extra"));
        Assert.Equal(4, ReopenWithMacros().VBProject.VBComponents.Count);

        static int Rank(string name) => Array.IndexOf(["ThisWorkbook", "Sheet1", "Module1", "Sheet2", "Sheet3"], name);
    }

    [Fact]
    public void Wrong_names_are_refused()
    {
        var module = AddModule(Hello);

        Assert.Throws<ArgumentException>(() => module.Name = "1st");
        Assert.Throws<ArgumentException>(() => module.Name = "Has space");
        Assert.Throws<ArgumentException>(() => module.Name = "sheet1");
        Assert.Throws<ArgumentException>(() => module.Name = "VBAProject");
        Assert.Throws<ArgumentException>(() => module.Name = "A\"\r\nDPB=\"\"");
        Assert.Throws<InvalidOperationException>(() => Wb.VBProject.VBComponents.Remove(Wb.VBProject.VBComponents["Sheet1"]));
        Assert.Throws<NotSupportedException>(() => Wb.VBProject.VBComponents.Add(vbext_ComponentType.vbext_ct_MSForm));
    }

    [Fact]
    public void Protected_project_is_kept_but_not_changed()
    {
        AddModule(Hello);
        using var file = SaveWithMacros();
        var locked = ChangeProject(file, root => ReplaceText(root, "PROJECT", "DPB=\"3735DC27E429EA2AEA2AEA\"", $"DPB=\"{new string('A', 74)}\""));
        var read = App.Workbooks.Open(file);

        Assert.Equal(vbext_ProjectProtection.vbext_pp_locked, read.VBProject.Protection);
        Assert.Throws<InvalidOperationException>(() => read.VBProject.VBComponents);
        read.Worksheets.Add();
        read.Worksheets["Sheet1"].Delete();

        using var saved = read.SaveValid();
        Assert.Equal(locked, ReadProject(saved));
    }

    [Fact]
    public void Change_removes_the_signature_and_compiled_code()
    {
        AddModule(Hello);
        using var file = SaveWithMacros();
        ChangeProject(file, root =>
        {
            var code = root.OpenStorage("VBA");
            using (var stream = code.CreateStream("__SRP_0"))
            {
                stream.Write([1, 2, 3]);
            }

            using var form = root.CreateStorage("Leftover").CreateStream("f");
            form.Write([1]);
        });
        using (var document = SpreadsheetDocument.Open(file, isEditable: true))
        {
            var part = document.WorkbookPart!.VbaProjectPart!.AddExtendedPart(
                "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature", "application/vnd.ms-office.vbaProjectSignature", ".bin");
            part.FeedData(new MemoryStream([1]));
        }

        file.Position = 0;
        var read = App.Workbooks.Open(file);
        using (var unchanged = SpreadsheetDocument.Open(read.SaveValid(), isEditable: false))
        {
            Assert.Single(unchanged.WorkbookPart!.VbaProjectPart!.Parts);
        }

        read.VBProject.VBComponents["Module1"].CodeModule.InsertLines(1, "' changed");
        using var saved = read.SaveValid();
        using var changed = SpreadsheetDocument.Open(saved, isEditable: false);
        Assert.Empty(changed.WorkbookPart!.VbaProjectPart!.Parts);
        using var project = RootStorage.Open(new MemoryStream(ReadProject(saved)));
        Assert.False(project.OpenStorage("VBA").ContainsEntry("__SRP_0"));
    }

    [Fact]
    public void Damaged_project_is_reported()
    {
        AddModule(Hello);
        var project = ReadProject(SaveWithMacros());
        var random = new Random(1);
        for (var number = 0; number < 300; number++)
        {
            var damaged = (byte[])project.Clone();
            for (var count = 0; count < 20; count++)
            {
                damaged[random.Next(damaged.Length)] = (byte)random.Next(256);
            }

            try
            {
                VbaProjectFile.Read(damaged);
            }
            catch (InvalidDataException)
            {
                // Expected: every other exception fails the test.
            }
        }

        Assert.Throws<InvalidDataException>(() => VbaProjectFile.Read([1, 2, 3]));
    }

    [Fact]
    public void Small_data_cannot_fill_the_memory()
    {
        // Each chunk repeats one letter 4096 times.
        byte[] data = [1, .. Enumerable.Repeat<byte[]>([0x03, 0xB0, 0x02, (byte)'a', 0xFC, 0x0F], 20_000).SelectMany(chunk => chunk)];

        Assert.Throws<InvalidDataException>(() => VbaCompressor.Decompress(data));
        Assert.Equal(new string('a', 4096), Encoding.ASCII.GetString(VbaCompressor.Decompress(data.AsSpan(0, 7))));
    }

    [Fact]
    public void Shape_runs_a_macro()
    {
        AddModule(Hello);
        var button = Ws.Shapes.AddShape(MsoAutoShapeType.msoShapeRoundedRectangle, 20, 20, 120, 30);
        button.TextFrame2.TextRange.Text = "Say hello";
        button.TextFrame2.TextRange.Font.Bold = true;
        button.Fill.ForeColor.RGB = System.Drawing.Color.SeaGreen;
        button.Line.Visible = false;
        button.OnAction = "Hello";
        Ws.Range["A1:A2"].Value = 1;
        var chart = Ws.Shapes.AddChart2(XlChartType.xlLine, 20, 100);
        chart.Chart.SetSourceData(Ws.Range["A1:A2"]);
        chart.OnAction = "Module1.Hello";

        var read = ReopenWithMacros().Worksheets[1].Shapes;

        Assert.Equal(["Hello", "Module1.Hello"], read.Select(shape => shape.OnAction));
        Assert.Equal("Say hello", read[1].TextFrame2.TextRange.Text);
        Assert.True(read[1].TextFrame2.TextRange.Font.Bold);
        Assert.Equal(MsoShapeType.msoAutoShape, read[1].Type);
        read[1].OnAction = string.Empty;
        Assert.Equal(string.Empty, read[1].OnAction);
        Assert.Throws<InvalidOperationException>(() => read[2].TextFrame2);
    }

    private static byte[] ReadProject(Stream file)
    {
        file.Position = 0;
        using var document = SpreadsheetDocument.Open(file, isEditable: false);
        using var stream = document.WorkbookPart!.VbaProjectPart!.GetStream();
        using var data = new MemoryStream();
        stream.CopyTo(data);
        return data.ToArray();
    }

    /// <summary>Changes vbaProject.bin inside a saved workbook and returns its new contents.</summary>
    private static byte[] ChangeProject(Stream file, Action<RootStorage> change)
    {
        using var data = new MemoryStream();
        data.Write(ReadProject(file));
        data.Position = 0;
        using (var root = RootStorage.Open(data, StorageModeFlags.LeaveOpen))
        {
            change(root);
        }

        data.Position = 0;
        file.Position = 0;
        using (var document = SpreadsheetDocument.Open(file, isEditable: true))
        {
            document.WorkbookPart!.VbaProjectPart!.FeedData(data);
        }

        file.Position = 0;
        return data.ToArray();
    }

    private static void ReplaceText(RootStorage root, string name, string old, string text)
    {
        byte[] data;
        using (var stream = root.OpenStream(name))
        {
            data = new byte[stream.Length];
            stream.ReadExactly(data);
        }

        var changed = Encoding.Latin1.GetString(data).Replace(old, text);
        Assert.Contains(text, changed);
        root.Delete(name);
        using var target = root.CreateStream(name);
        target.Write(Encoding.Latin1.GetBytes(changed));
    }

    private VBComponent AddModule(string code)
    {
        var module = Wb.VBProject.VBComponents.Add(vbext_ComponentType.vbext_ct_StdModule);
        module.CodeModule.AddFromString(code);
        return module;
    }

    private MemoryStream SaveWithMacros()
    {
        Wb.SaveAs(new MemoryStream(), XlFileFormat.xlOpenXMLWorkbookMacroEnabled);
        return Wb.SaveValid();
    }

    private Workbook ReopenWithMacros() => App.Workbooks.Open(SaveWithMacros());
}
