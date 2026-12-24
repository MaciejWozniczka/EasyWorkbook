using System.Buffers.Binary;

namespace EasyWorkbook.Macros;

/// <summary>A record of the "dir" stream, which describes a macro project (MS-OVBA 2.3.4.2).</summary>
internal sealed record VbaRecord(ushort Id, byte[] Data)
{
    public const ushort CodePage = 0x03;
    public const ushort ProjectName = 0x04;
    public const ushort ModuleCount = 0x0F;
    public const ushort End = 0x10;
    public const ushort Cookie = 0x13;
    public const ushort ModuleName = 0x19;
    public const ushort ModuleStreamName = 0x1A;
    public const ushort ModuleSourceOffset = 0x31;
    public const ushort ModuleStreamNameUnicode = 0x32;
    public const ushort ModuleNameUnicode = 0x47;
    public const ushort ModuleEnd = 0x2B;

    private const ushort ProjectVersion = 0x09;
    private const int HeaderLength = 6;

    public static VbaRecord Number(ushort id, uint value)
    {
        var data = new byte[sizeof(uint)];
        BinaryPrimitives.WriteUInt32LittleEndian(data, value);
        return new VbaRecord(id, data);
    }

    public static VbaRecord ShortNumber(ushort id, int value)
    {
        var data = new byte[sizeof(ushort)];
        BinaryPrimitives.WriteUInt16LittleEndian(data, (ushort)value);
        return new VbaRecord(id, data);
    }

    public static List<VbaRecord> ReadAll(byte[] stream)
    {
        var records = new List<VbaRecord>();
        var position = 0;
        while (position + HeaderLength <= stream.Length)
        {
            var id = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(position));
            var length = BinaryPrimitives.ReadUInt32LittleEndian(stream.AsSpan(position + sizeof(ushort)));

            // The version record states 4 bytes, but has 6.
            var size = id == ProjectVersion ? 6 : length;
            position += HeaderLength;
            if (size > stream.Length - position)
            {
                throw new InvalidDataException("The macro project is damaged.");
            }

            records.Add(new VbaRecord(id, stream[position..(position + (int)size)]));
            position += (int)size;
            if (id == End)
            {
                break;
            }
        }

        return records;
    }

    public void Write(BinaryWriter writer)
    {
        writer.Write(Id);
        writer.Write(Id == ProjectVersion ? 4 : Data.Length);
        writer.Write(Data);
    }
}
