namespace EasyWorkbook.Samples;

/// <summary>A file that needs a password to be opened.</summary>
internal static class PasswordSample
{
    private const string Password = "test";

    public static void Create(string path)
    {
        using var app = new Application();
        var wb = app.Workbooks.Add();
        wb.Worksheets[1].Range["A1"].Value = "This file is encrypted. Its password is: " + Password;
        wb.SaveAs(path, Password: Password);
    }
}
