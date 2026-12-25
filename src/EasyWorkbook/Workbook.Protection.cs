using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

public sealed partial class Workbook
{
    /// <summary>The longest password that Excel accepts.</summary>
    private const int MaxPasswordLength = 255;

    private string? _password;

    /// <summary>True when the file is encrypted and needs a password to be opened.</summary>
    public bool HasPassword => _password is not null;

    /// <summary>
    /// Password needed to open the file, which is encrypted when it is saved. An empty text removes the password.
    /// As in VBA, reading returns asterisks and never the password itself.
    /// </summary>
    public string Password
    {
        get => HasPassword ? "********" : string.Empty;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            ChangePassword(value);
        }
    }

    /// <summary>True when sheets cannot be added, deleted, renamed or moved in Excel.</summary>
    public bool ProtectStructure => Document.WorkbookProtection?.LockStructure?.Value ?? false;

    /// <summary>Protects the list of sheets against changes in Excel. This library can still change it.</summary>
    /// <param name="Password">Password needed to remove the protection.</param>
    /// <param name="Structure">Protects the list of sheets.</param>
    /// <remarks>Protection prevents accidental changes. To encrypt the file, set <see cref="Password"/>.</remarks>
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

    private void ChangePassword(string? password)
    {
        if (password is null)
        {
            return;
        }

        if (password.Length > MaxPasswordLength)
        {
            throw new ArgumentException($"A password can have at most {MaxPasswordLength} characters.");
        }

        _password = password.Length == 0 ? null : password;
        Saved = false;
    }
}
