using System.Globalization;
using System.Security.Cryptography;
using System.Xml.Linq;

namespace EasyWorkbook.Encryption;

/// <summary>Sizes, salt and hash algorithm of AES encryption, as stored in the description of an encrypted file.</summary>
internal sealed record CipherSettings(byte[] Salt, int KeySize, int HashSize, HashAlgorithmName Hash)
{
    private static readonly Dictionary<string, (HashAlgorithmName Name, int Size)> Hashes = new(StringComparer.OrdinalIgnoreCase)
    {
        ["SHA1"] = (HashAlgorithmName.SHA1, 20),
        ["SHA-1"] = (HashAlgorithmName.SHA1, 20),
        ["SHA256"] = (HashAlgorithmName.SHA256, 32),
        ["SHA384"] = (HashAlgorithmName.SHA384, 48),
        ["SHA512"] = (HashAlgorithmName.SHA512, 64),
    };

    /// <summary>AES always works on blocks of this size.</summary>
    public int BlockSize => 16;

    public static CipherSettings Create() => new(RandomNumberGenerator.GetBytes(16), 32, 64, HashAlgorithmName.SHA512);

    public static CipherSettings Read(XElement element)
    {
        var keyBits = element.Attribute("keyBits")?.Value;
        if (element.Attribute("cipherAlgorithm")?.Value != "AES"
            || element.Attribute("cipherChaining")?.Value != "ChainingModeCBC"
            || keyBits is not ("128" or "192" or "256")
            || !Hashes.TryGetValue(element.Attribute("hashAlgorithm")?.Value ?? string.Empty, out var hash))
        {
            throw new InvalidDataException("The file is encrypted in a way that is not supported.");
        }

        var salt = Convert.FromBase64String(element.Attribute("saltValue")?.Value ?? string.Empty);
        return new CipherSettings(salt, int.Parse(keyBits, CultureInfo.InvariantCulture) / 8, hash.Size, hash.Name);
    }

    public object[] ToAttributes() =>
    [
        new XAttribute("saltSize", Salt.Length),
        new XAttribute("blockSize", BlockSize),
        new XAttribute("keyBits", KeySize * 8),
        new XAttribute("hashSize", HashSize),
        new XAttribute("cipherAlgorithm", "AES"),
        new XAttribute("cipherChaining", "ChainingModeCBC"),
        new XAttribute("hashAlgorithm", Hash.Name!),
        new XAttribute("saltValue", Convert.ToBase64String(Salt)),
    ];

    /// <summary>The initialization vector for a part of the file.</summary>
    public byte[] VectorFor(byte[] block) => Fit(HashOf([.. Salt, .. block]), BlockSize);

    public byte[] HashOf(ReadOnlySpan<byte> data)
    {
        using var hash = IncrementalHash.CreateHash(Hash);
        hash.AppendData(data);
        return hash.GetHashAndReset();
    }

    /// <summary>Cuts a value to the length, or fills it with the byte chosen by the specification.</summary>
    public static byte[] Fit(byte[] value, int length)
    {
        if (value.Length == length)
        {
            return value;
        }

        var result = new byte[length];
        Array.Fill(result, (byte)0x36);
        value.AsSpan(0, Math.Min(value.Length, length)).CopyTo(result);
        return result;
    }
}
