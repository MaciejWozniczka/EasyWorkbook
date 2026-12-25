using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using EasyWorkbook.Storage;
using OpenMcdf;

namespace EasyWorkbook.Encryption;

/// <summary>
/// Files with a password: an OLE container that holds the encrypted package and a description of the encryption, as
/// specified in [MS-OFFCRYPTO].
/// </summary>
internal static class EncryptedFile
{
    private const string InfoName = "EncryptionInfo";
    private const string PackageName = "EncryptedPackage";

    /// <summary>Excel encrypts some protected files with this password and opens them without asking.</summary>
    public const string DefaultPassword = "VelvetSweatshop";

    private static readonly byte[] ContainerSignature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    /// <summary>Tells whether the file is a container with an encrypted package. Old .xls files are containers too.</summary>
    public static bool IsEncrypted(MemoryStream file)
    {
        if (!file.GetBuffer().AsSpan(0, (int)file.Length).StartsWith(ContainerSignature))
        {
            return false;
        }

        return Read(file, root => root.ContainsEntry(InfoName) && root.ContainsEntry(PackageName));
    }

    /// <summary>Replaces the file with the decrypted package and returns the password that fits.</summary>
    /// <exception cref="UnauthorizedAccessException">The password is missing or wrong.</exception>
    public static string Decrypt(ref MemoryStream file, string? password)
    {
        var (info, package) = Read(file, root => (root.ReadStream(InfoName), root.ReadStream(PackageName)));
        try
        {
            IPackageEncryption encryption = VersionOf(info) switch
            {
                (4, 4) => AgileEncryption.Read(info[8..]),
                (2 or 3 or 4, 2) => StandardEncryption.Read(info[8..]),
                _ => throw new InvalidDataException("The file is encrypted in a way that is not supported."),
            };

            // A file must not cost more time than usual before anyone gives its password.
            var candidates = new[] { password, encryption.SpinCount <= PasswordHash.SpinCount ? DefaultPassword : null };
            foreach (var candidate in candidates.OfType<string>().Where(text => text.Length > 0))
            {
                if (encryption.Decrypt(package, candidate) is { } data)
                {
                    file = new MemoryStream();
                    file.Write(data);
                    return candidate;
                }
            }

            throw new UnauthorizedAccessException(string.IsNullOrEmpty(password)
                ? "The file is encrypted. Give its password in the argument Password."
                : "The password for the file is wrong.");
        }
        catch (Exception exception) when (exception is XmlException or FormatException or CryptographicException or ArgumentException or OverflowException)
        {
            throw Damaged(exception);
        }
    }

    public static void Encrypt(MemoryStream file, string password, Stream target)
    {
        var (info, package) = AgileEncryption.Encrypt(file.GetBuffer().AsSpan(0, (int)file.Length), password);
        using var container = new MemoryStream();
        using (var root = RootStorage.Create(container, flags: StorageModeFlags.LeaveOpen))
        {
            WriteDataSpaces(root.CreateStorage("\u0006DataSpaces"));
            root.WriteStream(InfoName, [4, 0, 4, 0, 0x40, 0, 0, 0, .. info]);
            root.WriteStream(PackageName, package);
        }

        container.Position = 0;
        container.CopyTo(target);
    }

    /// <summary>The package starts with its real length, because encryption fills the last block.</summary>
    public static int LengthOf(byte[] package)
    {
        var length = package.Length < sizeof(long) ? -1 : BinaryPrimitives.ReadInt64LittleEndian(package);
        return length >= 0 && length <= package.Length - sizeof(long)
            ? (int)length
            : throw new InvalidDataException("The encrypted file is damaged.");
    }

    private static (int Major, int Minor) VersionOf(byte[] info) => info.Length < 8
        ? throw new InvalidDataException("The encrypted file is damaged.")
        : (BinaryPrimitives.ReadUInt16LittleEndian(info), BinaryPrimitives.ReadUInt16LittleEndian(info.AsSpan(2)));

    private static T Read<T>(MemoryStream file, Func<RootStorage, T> read)
    {
        try
        {
            file.Position = 0;
            using var root = RootStorage.Open(file, StorageModeFlags.LeaveOpen);
            return read(root);
        }
        catch (Exception exception) when (exception is IOException or ArgumentException or InvalidOperationException or NotSupportedException
            or FormatException or OverflowException or IndexOutOfRangeException)
        {
            throw Damaged(exception);
        }
    }

    private static InvalidDataException Damaged(Exception exception) => new("The encrypted file is damaged.", exception);

    /// <summary>Constant streams that tell Office how the package was transformed.</summary>
    private static void WriteDataSpaces(OpenMcdf.Storage storage)
    {
        const string SpaceName = "StrongEncryptionDataSpace";
        const string TransformName = "StrongEncryptionTransform";
        byte[] version = [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0];
        byte[] reference = [.. Number(1), .. Number(0), .. Text(PackageName), .. Text(SpaceName)];
        byte[] transform = [.. Number(1), .. Text("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}")];
        storage.WriteStream("Version", [.. Text("Microsoft.Container.DataSpaces"), .. version]);
        storage.WriteStream("DataSpaceMap", [.. Number(8), .. Number(1), .. Number(reference.Length + 4), .. reference]);
        storage.CreateStorage("DataSpaceInfo").WriteStream(SpaceName, [.. Number(8), .. Number(1), .. Text(TransformName)]);
        storage.CreateStorage("TransformInfo").CreateStorage(TransformName).WriteStream("\u0006Primary",
            [
                .. Number(transform.Length + 4), .. transform, .. Text("Microsoft.Container.EncryptionTransform"), .. version,
                .. Number(0), .. Number(0), .. Number(0), .. Number(4),
            ]);

        static byte[] Number(int value) => [(byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24)];

        // The length comes first, and zeros fill the text to a multiple of four bytes.
        static byte[] Text(string text)
        {
            var bytes = Encoding.Unicode.GetBytes(text);
            return [.. Number(bytes.Length), .. bytes, .. new byte[bytes.Length % 4]];
        }
    }
}
