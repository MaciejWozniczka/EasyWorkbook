using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

public sealed partial class Worksheet
{
    /// <summary>True when the sheet is protected.</summary>
    public bool ProtectContents => Frame.GetFirstChild<S.SheetProtection>()?.Sheet?.Value ?? false;

    /// <summary>Protects locked cells against changes in Excel. This library can still change them.</summary>
    /// <param name="Password">Password needed to remove the protection.</param>
    /// <param name="DrawingObjects">Protects drawings.</param>
    /// <param name="Contents">Protects locked cells.</param>
    /// <param name="Scenarios">Protects scenarios.</param>
    /// <param name="AllowFormattingCells">Lets users format cells.</param>
    /// <param name="AllowFormattingColumns">Lets users format columns.</param>
    /// <param name="AllowFormattingRows">Lets users format rows.</param>
    /// <param name="AllowInsertingColumns">Lets users insert columns.</param>
    /// <param name="AllowInsertingRows">Lets users insert rows.</param>
    /// <param name="AllowInsertingHyperlinks">Lets users insert hyperlinks.</param>
    /// <param name="AllowDeletingColumns">Lets users delete columns.</param>
    /// <param name="AllowDeletingRows">Lets users delete rows.</param>
    /// <param name="AllowSorting">Lets users sort.</param>
    /// <param name="AllowFiltering">Lets users filter.</param>
    /// <param name="AllowUsingPivotTables">Lets users change pivot tables.</param>
    /// <remarks>Protection prevents accidental changes. It does not encrypt the file.</remarks>
    public void Protect(
        string? Password = null,
        bool DrawingObjects = true,
        bool Contents = true,
        bool Scenarios = true,
        bool AllowFormattingCells = false,
        bool AllowFormattingColumns = false,
        bool AllowFormattingRows = false,
        bool AllowInsertingColumns = false,
        bool AllowInsertingRows = false,
        bool AllowInsertingHyperlinks = false,
        bool AllowDeletingColumns = false,
        bool AllowDeletingRows = false,
        bool AllowSorting = false,
        bool AllowFiltering = false,
        bool AllowUsingPivotTables = false)
    {
        // Files store what is forbidden; permissions are forbidden by default and written only when allowed.
        var protection = new S.SheetProtection
        {
            Sheet = Contents ? true : null,
            Objects = DrawingObjects ? true : null,
            Scenarios = Scenarios ? true : null,
            FormatCells = AllowFormattingCells ? false : null,
            FormatColumns = AllowFormattingColumns ? false : null,
            FormatRows = AllowFormattingRows ? false : null,
            InsertColumns = AllowInsertingColumns ? false : null,
            InsertRows = AllowInsertingRows ? false : null,
            InsertHyperlinks = AllowInsertingHyperlinks ? false : null,
            DeleteColumns = AllowDeletingColumns ? false : null,
            DeleteRows = AllowDeletingRows ? false : null,
            Sort = AllowSorting ? false : null,
            AutoFilter = AllowFiltering ? false : null,
            PivotTables = AllowUsingPivotTables ? false : null,
        };
        if (!string.IsNullOrEmpty(Password))
        {
            var (hash, salt, spinCount) = PasswordHash.Create(Password);
            protection.AlgorithmName = PasswordHash.Algorithm;
            protection.HashValue = hash;
            protection.SaltValue = salt;
            protection.SpinCount = spinCount;
        }

        Frame.SetChild(protection);
        Workbook.Saved = false;
    }

    /// <summary>Removes the protection.</summary>
    /// <param name="Password">Password given when the sheet was protected.</param>
    /// <exception cref="UnauthorizedAccessException">The password is wrong.</exception>
    public void Unprotect(string? Password = null)
    {
        if (Frame.GetFirstChild<S.SheetProtection>() is not { } protection)
        {
            return;
        }

        var stored = new StoredPassword(
            protection.AlgorithmName?.Value,
            protection.HashValue?.Value,
            protection.SaltValue?.Value,
            protection.SpinCount?.Value,
            protection.Password?.Value);
        if (!stored.Matches(Password ?? string.Empty))
        {
            throw new UnauthorizedAccessException($"The password for the sheet '{Name}' is wrong.");
        }

        protection.Remove();
        Workbook.Saved = false;
    }
}
