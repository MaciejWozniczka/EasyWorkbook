using System.Buffers.Binary;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace EasyWorkbook.Storage;

/// <summary>
/// Password hashes for the protection of sheets and workbooks and, with another order of data, for encrypted files.
/// </summary>
internal static class PasswordHash
{
    public const string Algorithm = "SHA-512";
    public const uint SpinCount = 100_000;

    /// <summary>More iterations than this only serve to block the program that opens the file.</summary>
    public const uint MaxSpinCount = 10_000_000;

    public static (string Hash, string Salt, uint SpinCount) Create(string password)
    {
        var salt = RandomNumberGenerator.GetBytes(16);
        return (Convert.ToBase64String(Compute(password, salt, SpinCount, HashAlgorithmName.SHA512)), Convert.ToBase64String(salt), SpinCount);
    }

    /// <summary>The 16-bit hash used by Excel 2010 and older.</summary>
    public static string Legacy(string password)
    {
        var hash = 0;
        for (var index = password.Length - 1; index >= 0; index--)
        {
            hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7FFF);
            hash ^= password[index];
        }

        hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7FFF);
        return (hash ^ password.Length ^ 0xCE4B).ToString("X4", CultureInfo.InvariantCulture);
    }

    /// <param name="password">The password.</param>
    /// <param name="salt">Random bytes stored in the file.</param>
    /// <param name="spinCount">Number of iterations, which slows down guessing.</param>
    /// <param name="algorithm">Hash algorithm.</param>
    /// <param name="counterFirst">True for encrypted files, where the number of the iteration comes before the hash.</param>
    public static byte[] Compute(string password, byte[] salt, uint spinCount, HashAlgorithmName algorithm, bool counterFirst = false)
    {
        using var hash = IncrementalHash.CreateHash(algorithm);
        hash.AppendData(salt);
        hash.AppendData(Encoding.Unicode.GetBytes(password));
        var current = hash.GetHashAndReset();
        Span<byte> counter = stackalloc byte[4];
        for (uint round = 0; round < spinCount; round++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(counter, round);
            hash.AppendData(counterFirst ? counter : current);
            hash.AppendData(counterFirst ? current : counter);
            hash.GetHashAndReset(current);
        }

        return current;
    }
}

/// <summary>A password as stored in a protected file: a salted hash, the old 16-bit hash, or nothing.</summary>
internal sealed record StoredPassword(string? Algorithm, string? Hash, string? Salt, uint? SpinCount, string? LegacyHash)
{
    public bool Matches(string password)
    {
        if (Hash is null)
        {
            return LegacyHash is null || LegacyHash.Equals(PasswordHash.Legacy(password), StringComparison.OrdinalIgnoreCase);
        }

        if (SpinCount > PasswordHash.MaxSpinCount)
        {
            throw new InvalidDataException("The protection settings are damaged.");
        }

        var algorithm = new HashAlgorithmName((Algorithm ?? PasswordHash.Algorithm).Replace("-", string.Empty));
        var computed = PasswordHash.Compute(password, Convert.FromBase64String(Salt ?? string.Empty), SpinCount ?? 0, algorithm);
        return CryptographicOperations.FixedTimeEquals(computed, Convert.FromBase64String(Hash));
    }
}
