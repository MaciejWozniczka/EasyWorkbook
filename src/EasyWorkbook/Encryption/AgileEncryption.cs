using System.Buffers.Binary;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using EasyWorkbook.Storage;

namespace EasyWorkbook.Encryption;

/// <summary>
/// Encryption of Excel 2010 and newer. A random key encrypts the package in segments; the password only encrypts that
/// key. A keyed hash of the package reveals changes made without the password.
/// </summary>
internal sealed class AgileEncryption
{
    private const int SegmentSize = 4096;
    private const string PasswordUri = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

    private static readonly XNamespace Main = "http://schemas.microsoft.com/office/2006/encryption";
    private static readonly XNamespace Key = PasswordUri;

    // Constants of the specification that make keys and vectors for different purposes different.
    private static readonly byte[] VerifierInputBlock = [0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79];
    private static readonly byte[] VerifierHashBlock = [0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E];
    private static readonly byte[] KeyValueBlock = [0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6];
    private static readonly byte[] IntegrityKeyBlock = [0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6];
    private static readonly byte[] IntegrityHashBlock = [0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33];

    private readonly CipherSettings _data;
    private readonly CipherSettings _key;
    private readonly uint _spinCount;
    private readonly byte[] _verifierInput;
    private readonly byte[] _verifierHash;
    private readonly byte[] _keyValue;
    private readonly (byte[] Key, byte[] Hash)? _integrity;

    private AgileEncryption(XElement root)
    {
        _data = CipherSettings.Read(Child(root, Main + "keyData"));
        var key = root.Descendants(Key + "encryptedKey").FirstOrDefault()
            ?? throw new InvalidDataException("The file is encrypted with a certificate, which is not supported.");
        _key = CipherSettings.Read(key);
        _spinCount = uint.Parse(Attribute(key, "spinCount"), CultureInfo.InvariantCulture);
        if (_spinCount > PasswordHash.MaxSpinCount)
        {
            throw new InvalidDataException("The encrypted file is damaged.");
        }

        _verifierInput = Bytes(key, "encryptedVerifierHashInput");
        _verifierHash = Bytes(key, "encryptedVerifierHashValue");
        _keyValue = Bytes(key, "encryptedKeyValue");
        _integrity = root.Element(Main + "dataIntegrity") is { } integrity
            ? (Bytes(integrity, "encryptedHmacKey"), Bytes(integrity, "encryptedHmacValue"))
            : null;
    }

    public static AgileEncryption Read(byte[] description)
    {
        using var reader = XmlReader.Create(new MemoryStream(description), Xml.ReaderSettings);
        return new AgileEncryption(XElement.Load(reader));
    }

    /// <summary>Encrypts the package with AES-256 and SHA-512, as Excel does.</summary>
    public static (byte[] Description, byte[] Package) Encrypt(ReadOnlySpan<byte> package, string password)
    {
        var (data, key) = (CipherSettings.Create(), CipherSettings.Create());
        var secret = RandomNumberGenerator.GetBytes(data.KeySize);
        var encrypted = new byte[sizeof(long) + Padded(package.Length, data.BlockSize)];
        BinaryPrimitives.WriteInt64LittleEndian(encrypted, package.Length);
        package.CopyTo(encrypted.AsSpan(sizeof(long)));
        using (var aes = Aes.Create())
        {
            aes.Key = secret;
            foreach (var (segment, vector) in Segments(encrypted, data))
            {
                aes.EncryptCbc(segment.Span, vector, segment.Span, PaddingMode.None);
            }
        }

        var integrityKey = RandomNumberGenerator.GetBytes(data.HashSize);
        var hash = PasswordHash.Compute(password, key.Salt, PasswordHash.SpinCount, key.Hash, counterFirst: true);
        var verifier = RandomNumberGenerator.GetBytes(key.Salt.Length);
        var description = new XElement(
            Main + "encryption",
            new XAttribute(XNamespace.Xmlns + "p", PasswordUri),
            new XElement(Main + "keyData", data.ToAttributes()),
            new XElement(
                Main + "dataIntegrity",
                Attribute("encryptedHmacKey", Transform(secret, data, IntegrityKeyBlock, integrityKey, encrypts: true)),
                Attribute("encryptedHmacValue", Transform(
                    secret, data, IntegrityHashBlock, KeyedHash(data.Hash, integrityKey, encrypted), encrypts: true))),
            new XElement(
                Main + "keyEncryptors",
                new XElement(
                    Main + "keyEncryptor",
                    new XAttribute("uri", PasswordUri),
                    new XElement(
                        Key + "encryptedKey",
                        new XAttribute("spinCount", PasswordHash.SpinCount),
                        key.ToAttributes(),
                        Attribute("encryptedVerifierHashInput", WithPassword(hash, key, VerifierInputBlock, verifier, encrypts: true)),
                        Attribute("encryptedVerifierHashValue", WithPassword(hash, key, VerifierHashBlock, key.HashOf(verifier), encrypts: true)),
                        Attribute("encryptedKeyValue", WithPassword(hash, key, KeyValueBlock, secret, encrypts: true))))));
        var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + description.ToString(SaveOptions.DisableFormatting);
        return (Encoding.UTF8.GetBytes(xml), encrypted);
    }

    /// <summary>Returns the package, or null when the password is wrong.</summary>
    public byte[]? Decrypt(byte[] package, string password)
    {
        var hash = PasswordHash.Compute(password, _key.Salt, _spinCount, _key.Hash, counterFirst: true);
        var verifier = WithPassword(hash, _key, VerifierInputBlock, _verifierInput, encrypts: false);
        var expected = WithPassword(hash, _key, VerifierHashBlock, _verifierHash, encrypts: false);
        var actual = _key.HashOf(verifier.AsSpan(0, Math.Min(verifier.Length, _key.Salt.Length)));
        if (expected.Length < actual.Length || !CryptographicOperations.FixedTimeEquals(actual, expected.AsSpan(0, actual.Length)))
        {
            return null;
        }

        var secret = WithPassword(hash, _key, KeyValueBlock, _keyValue, encrypts: false)[.._data.KeySize];
        CheckIntegrity(secret, package);
        var length = EncryptedFile.LengthOf(package);
        using var aes = Aes.Create();
        aes.Key = secret;
        foreach (var (segment, vector) in Segments(package, _data))
        {
            aes.DecryptCbc(segment.Span, vector, segment.Span, PaddingMode.None);
        }

        return package.AsSpan(sizeof(long), length).ToArray();
    }

    private static byte[] KeyedHash(HashAlgorithmName algorithm, byte[] key, byte[] data)
    {
        using var hash = IncrementalHash.CreateHMAC(algorithm, key);
        hash.AppendData(data);
        return hash.GetHashAndReset();
    }

    /// <summary>Encrypts or decrypts with a key made from the password.</summary>
    private static byte[] WithPassword(byte[] hash, CipherSettings settings, byte[] block, byte[] value, bool encrypts) => Transform(
        CipherSettings.Fit(settings.HashOf([.. hash, .. block]), settings.KeySize), settings.Salt, settings.BlockSize, value, encrypts);

    /// <summary>Encrypts or decrypts with the key of the package.</summary>
    private static byte[] Transform(byte[] key, CipherSettings settings, byte[] block, byte[] value, bool encrypts) =>
        Transform(key, settings.VectorFor(block), settings.BlockSize, value, encrypts);

    private static byte[] Transform(byte[] key, byte[] vector, int blockSize, byte[] value, bool encrypts)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        var fitted = CipherSettings.Fit(vector, blockSize);
        if (!encrypts)
        {
            return aes.DecryptCbc(value, fitted, PaddingMode.None);
        }

        var padded = new byte[Padded(value.Length, blockSize)];
        value.CopyTo(padded, 0);
        return aes.EncryptCbc(padded, fitted, PaddingMode.None);
    }

    private static IEnumerable<(Memory<byte> Segment, byte[] Vector)> Segments(byte[] package, CipherSettings settings)
    {
        var number = new byte[sizeof(int)];
        for (var (offset, index) = (sizeof(long), 0); offset < package.Length; (offset, index) = (offset + SegmentSize, index + 1))
        {
            BinaryPrimitives.WriteInt32LittleEndian(number, index);
            yield return (package.AsMemory(offset, Math.Min(SegmentSize, package.Length - offset)), settings.VectorFor(number));
        }
    }

    private static int Padded(int length, int blockSize) => checked((length + blockSize - 1) / blockSize * blockSize);

    private static XElement Child(XElement parent, XName name) =>
        parent.Element(name) ?? throw new InvalidDataException("The encrypted file is damaged.");

    private static XAttribute Attribute(string name, byte[] value) => new(name, Convert.ToBase64String(value));

    private static string Attribute(XElement element, string name) =>
        element.Attribute(name)?.Value ?? throw new InvalidDataException("The encrypted file is damaged.");

    private static byte[] Bytes(XElement element, string name) => Convert.FromBase64String(Attribute(element, name));

    private void CheckIntegrity(byte[] secret, byte[] package)
    {
        if (_integrity is not { } integrity)
        {
            return;
        }

        var key = Transform(secret, _data, IntegrityKeyBlock, integrity.Key, encrypts: false);
        var expected = Transform(secret, _data, IntegrityHashBlock, integrity.Hash, encrypts: false);
        var actual = KeyedHash(_data.Hash, key[..Math.Min(key.Length, _data.HashSize)], package);
        if (expected.Length < actual.Length || !CryptographicOperations.FixedTimeEquals(actual, expected.AsSpan(0, actual.Length)))
        {
            throw new InvalidDataException("The encrypted file is damaged or was changed without the password.");
        }
    }
}
