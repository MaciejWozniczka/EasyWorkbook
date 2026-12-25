namespace EasyWorkbook.Encryption;

/// <summary>A way of encrypting files that was read from the description in the file.</summary>
internal interface IPackageEncryption
{
    /// <summary>Number of iterations needed to check a password.</summary>
    uint SpinCount { get; }

    /// <summary>Returns the package, or null when the password is wrong.</summary>
    byte[]? Decrypt(byte[] package, string password);
}
