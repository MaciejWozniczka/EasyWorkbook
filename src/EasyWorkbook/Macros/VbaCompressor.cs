using System.Buffers.Binary;
using Kavod.Vba.Compression;

namespace EasyWorkbook.Macros;

/// <summary>Compression used in macro projects (MS-OVBA 2.4.1).</summary>
internal static class VbaCompressor
{
    private const int ChunkLength = 4096;

    /// <summary>More than any real project has; it stops small files that would fill the memory.</summary>
    private const int MaxChunks = 64 * 1024 * 1024 / ChunkLength;

    public static byte[] Decompress(ReadOnlySpan<byte> data)
    {
        if (CountChunks(data) > MaxChunks)
        {
            throw new InvalidDataException("The macro project is too large.");
        }

        try
        {
            return VbaCompression.Decompress(data.ToArray());
        }
        catch (Exception exception)
        {
            // The package reports damaged data with many types of exceptions.
            throw new InvalidDataException("The macro project is damaged.", exception);
        }
    }

    /// <summary>Counts chunks from their headers, whose lower 12 bits hold the length without 3 bytes.</summary>
    private static int CountChunks(ReadOnlySpan<byte> data)
    {
        var count = 0;
        for (var position = 1; position + sizeof(ushort) <= data.Length; count++)
        {
            position += (BinaryPrimitives.ReadUInt16LittleEndian(data[position..]) & 0x0FFF) + 3;
        }

        return count;
    }

    public static byte[] Compress(byte[] data)
    {
        try
        {
            return VbaCompression.Compress(data);
        }
        catch (Exception) when (data.Length % ChunkLength != 0)
        {
            // Only complete chunks can be stored when their contents do not compress, for example long Base64 texts. Spaces after
            // the last line do not change the code.
            var padded = new byte[(data.Length / ChunkLength + 1) * ChunkLength];
            Array.Fill(padded, (byte)' ');
            data.CopyTo(padded, 0);
            return VbaCompression.Compress(padded);
        }
    }
}
