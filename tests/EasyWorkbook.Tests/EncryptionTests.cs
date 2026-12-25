using System.Text;
using OpenMcdf;

namespace EasyWorkbook.Tests;

public class EncryptionTests : SheetTest
{
    private const string Secret = "zażółć 123";

    [Fact]
    public void Encrypted_workbook_opens_only_with_its_password()
    {
        Ws.Range["A1"].Value = "tajne";
        var file = Save(Secret);

        Assert.Equal([0xD0, 0xCF, 0x11, 0xE0], file.ToArray()[..4]);
        var missing = Assert.Throws<UnauthorizedAccessException>(() => App.Workbooks.Open(file));
        Assert.Contains("Password", missing.Message, StringComparison.Ordinal);
        file.Position = 0;
        Assert.Throws<UnauthorizedAccessException>(() => App.Workbooks.Open(file, "zażółć 124"));
        file.Position = 0;
        var read = App.Workbooks.Open(file, Secret);
        Assert.Equal("tajne", read.Worksheets[1].Range["A1"].Value);
        Assert.True(read.HasPassword);
        Assert.Equal("********", read.Password);
    }

    [Fact]
    public void Password_stays_until_it_is_removed()
    {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            Wb.SaveAs(path, Password: Secret);
            Wb.Close();
            var opened = App.Workbooks.Open(path, Password: Secret);
            opened.Worksheets[1].Range["A1"].Value = 1;
            opened.Save();
            Assert.Throws<UnauthorizedAccessException>(() => App.Workbooks.Open(path));

            using var copy = new MemoryStream();
            opened.SaveAs(copy, Password: string.Empty);
            Assert.Throws<DirectoryNotFoundException>(() => opened.SaveAs(Path.Combine(path, "none", "a.xlsx"), Password: string.Empty));
            opened.Save();
            Assert.Throws<UnauthorizedAccessException>(() => App.Workbooks.Open(path));
            copy.Position = 0;
            Assert.False(App.Workbooks.Open(copy).HasPassword);

            opened.Password = "new";
            Assert.False(opened.Saved);
            opened.Save();
            Assert.Throws<UnauthorizedAccessException>(() => App.Workbooks.Open(path, Password: Secret));

            opened.SaveAs(path, Password: string.Empty);
            Assert.False(opened.HasPassword);
            Assert.False(App.Workbooks.Open(path, Password: "not needed").HasPassword);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Macros_and_big_files_survive_encryption()
    {
        Wb.VBProject.VBComponents.Add(vbext_ComponentType.vbext_ct_StdModule).Name = "Tools";
        for (var row = 1; row <= 3000; row++)
        {
            Ws.Cells[row, 1].Value = Guid.NewGuid();
        }

        using var file = new MemoryStream();
        Wb.SaveAs(file, XlFileFormat.xlOpenXMLWorkbookMacroEnabled, Secret);
        file.Position = 0;
        var read = App.Workbooks.Open(file, Secret);

        Assert.Equal(Ws.Range["A3000"].Value, read.Worksheets[1].Range["A3000"].Value);
        Assert.Equal("Tools", read.VBProject.VBComponents["Tools"].Name);
    }

    [Fact]
    public void Changed_and_damaged_files_are_rejected()
    {
        var file = Save(Secret);
        Change(file, "EncryptedPackage", data => data[^1] ^= 1);
        Assert.Throws<InvalidDataException>(() => App.Workbooks.Open(file, Secret));

        file = Save(Secret);
        Change(file, "EncryptionInfo", data => data[20] = (byte)'>');
        Assert.Throws<InvalidDataException>(() => App.Workbooks.Open(file, Secret));

        file = Save(Secret);
        Change(file, "EncryptionInfo", data => data[0] = 9);
        Assert.Throws<InvalidDataException>(() => App.Workbooks.Open(file, Secret));

        file = Save(Secret);
        Change(file, "EncryptionInfo", data =>
        {
            var text = Encoding.UTF8.GetString(data);
            Encoding.UTF8.GetBytes(text.Replace("dataIntegrity", "dataintegrity", StringComparison.Ordinal)).CopyTo(data, 0);
        });
        Assert.Throws<InvalidDataException>(() => App.Workbooks.Open(file, Secret));

        file = Save(Secret);
        file.GetBuffer()[29] ^= 1;
        Assert.Throws<InvalidDataException>(() => App.Workbooks.Open(file, Secret));

        var cut = new MemoryStream(Save(Secret).ToArray()[..700]);
        Assert.Throws<InvalidDataException>(() => App.Workbooks.Open(cut, Secret));
    }

    [Fact]
    public void Password_has_a_limit_and_the_default_one_is_not_asked_for()
    {
        Assert.Throws<ArgumentException>(() => Wb.Password = new string('x', 256));
        Assert.Empty(Wb.Password);
        Assert.False(App.Workbooks.Open(Save("VelvetSweatshop")).HasPassword);
        Assert.False(App.Workbooks.Open(Save("VelvetSweatshop"), "not needed").HasPassword);
        Assert.Contains("argument", Assert.Throws<UnauthorizedAccessException>(() => App.Workbooks.Open(Save(Secret), "")).Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("standard-aes128.xlsx")]
    [InlineData("agile-sha1-aes128.xlsx")]
    public void Files_of_other_programs_are_read(string name)
    {
        var path = Path.Combine(AppContext.BaseDirectory, "Files", name);

        Assert.Equal("tajne", App.Workbooks.Open(path, Password: Secret).Worksheets[1].Range["A1"].Value);
        Assert.Throws<UnauthorizedAccessException>(() => App.Workbooks.Open(path, Password: "x"));
    }

    private static void Change(MemoryStream file, string name, Action<byte[]> change)
    {
        using (var root = RootStorage.Open(file, StorageModeFlags.LeaveOpen))
        {
            using var stream = root.OpenStream(name);
            var data = new byte[stream.Length];
            stream.ReadExactly(data);
            change(data);
            stream.Position = 0;
            stream.Write(data);
        }

        file.Position = 0;
    }

    private MemoryStream Save(string password)
    {
        var file = new MemoryStream();
        Wb.SaveAs(file, Password: password);
        file.Position = 0;
        return file;
    }
}
