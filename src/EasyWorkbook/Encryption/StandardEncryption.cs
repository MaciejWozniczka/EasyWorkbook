using System.Buffers.Binary;
using System.Security.Cryptography;
using EasyWorkbook.Storage;

namespace EasyWorkbook.Encryption;

/// <summary>Encryption of Excel 2007. It is weaker than the later one, so it is only read.</summary>
internal sealed class StandardEncryption
{
    private const uint SpinCount = 50_000;
    private const int SaltSize = 16;

    private readonly int _keySize;
    private readonly byte[] _salt;
    private readonly byte[] _verifier;
    private readonly byte[] _verifierHash;

    private StandardEncryption(int keySize, ReadOnlySpan<byte> verifier)
    {
        _keySize = keySize;
        _salt = verifier.Slice(4, SaltSize).ToArray();
        _verifier = verifier.Slice(20, 16).ToArray();
        _verifierHash = verifier.Slice(40, 32).ToArray();
    }

    public static StandardEncryption Read(ReadOnlySpan<byte> description)
    {
        // A header of the given length is followed by the verifier. Fields: flags, extra size, algorithm, hash, key bits.
        const int FixedLength = 20;
        var length = description.Length < 4 ? 0 : BinaryPrimitives.ReadInt32LittleEndian(description);
        const int VerifierLength = 72;
        if (length < FixedLength || length > description.Length - 4 - VerifierLength)
        {
            throw new InvalidDataException("The encrypted file is damaged.");
        }

        var header = description.Slice(4, length);
        var keyBits = BinaryPrimitives.ReadInt32LittleEndian(header[16..]);
        return BinaryPrimitives.ReadInt32LittleEndian(header[8..]) is 0x660E or 0x660F or 0x6610 && keyBits is 128 or 192 or 256
            ? new StandardEncryption(keyBits / 8, description[(4 + length)..])
            : throw new InvalidDataException("The file is encrypted in a way that is not supported.");
    }

    /// <summary>Returns the package, or null when the password is wrong.</summary>
    public byte[]? Decrypt(byte[] package, string password)
    {
        using var aes = Aes.Create();
        aes.Key = KeyFor(password);
        var actual = SHA1.HashData(aes.DecryptEcb(_verifier, PaddingMode.None));
        var expected = aes.DecryptEcb(_verifierHash, PaddingMode.None).AsSpan(0, actual.Length);
        if (!CryptographicOperations.FixedTimeEquals(actual, expected))
        {
            return null;
        }

        var length = EncryptedFile.LengthOf(package);
        var whole = (package.Length - sizeof(long)) / 16 * 16;
        return aes.DecryptEcb(package.AsSpan(sizeof(long), whole), PaddingMode.None)[..length];
    }

    private byte[] KeyFor(string password)
    {
        var hash = PasswordHash.Compute(password, _salt, SpinCount, HashAlgorithmName.SHA1, counterFirst: true);
        var final = SHA1.HashData([.. hash, 0, 0, 0, 0]);
        return [.. Derive(final, 0x36).Concat(Derive(final, 0x5C)).Take(_keySize)];
    }

    private static byte[] Derive(byte[] hash, byte filler)
    {
        var block = new byte[64];
        Array.Fill(block, filler);
        for (var index = 0; index < hash.Length; index++)
        {
            block[index] ^= hash[index];
        }

        return SHA1.HashData(block);
    }
}
