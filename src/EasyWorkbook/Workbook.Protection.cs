using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

public sealed partial class Workbook
{
    /// <summary>True when sheets cannot be added, deleted, renamed or moved in Excel.</summary>
    public bool ProtectStructure => Document.WorkbookProtection?.LockStructure?.Value ?? false;

    /// <summary>Protects the list of sheets against changes in Excel. This library can still change it.</summary>
    /// <param name="Password">Password needed to remove the protection.</param>
    /// <param name="Structure">Protects the list of sheets.</param>
    /// <remarks>Protection prevents accidental changes. It does not encrypt the file.</remarks>
    public void Protect(string? Password = null, bool Structure = true)
    {
        var protection = new S.WorkbookProtection { LockStructure = Structure ? true : null };
        if (!string.IsNullOrEmpty(Password))
        {
            var hash = PasswordHash.Create(Password);
            protection.WorkbookAlgorithmName = PasswordHash.Algorithm;
            protection.WorkbookHashValue = hash.Hash;
            protection.WorkbookSaltValue = hash.Salt;
            protection.WorkbookSpinCount = hash.SpinCount;
        }

        Document.WorkbookProtection = protection;
        Saved = false;
    }

    /// <summary>Removes the protection.</summary>
    /// <param name="Password">Password given when the workbook was protected.</param>
    /// <exception cref="UnauthorizedAccessException">The password is wrong.</exception>
    public void Unprotect(string? Password = null)
    {
        if (Document.WorkbookProtection is not { } protection)
        {
            return;
        }

        var stored = new StoredPassword(
            protection.WorkbookAlgorithmName?.Value,
            protection.WorkbookHashValue?.Value,
            protection.WorkbookSaltValue?.Value,
            protection.WorkbookSpinCount?.Value,
            protection.WorkbookPassword?.Value);
        if (!stored.Matches(Password ?? string.Empty))
        {
            throw new UnauthorizedAccessException("The password for the workbook is wrong.");
        }

        Document.WorkbookProtection = null;
        Saved = false;
    }
}
