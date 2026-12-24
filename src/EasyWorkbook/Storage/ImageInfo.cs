using System.Buffers.Binary;
using DocumentFormat.OpenXml.Packaging;

namespace EasyWorkbook.Storage;

/// <summary>Type and natural size of a picture, read from the beginning of its file.</summary>
internal sealed record ImageInfo(PartTypeInfo PartType, double Width, double Height)
{
    private const double PointsPerInch = 72;
    private const double DefaultDpi = 96;
    private const double InchesPerMeter = 39.3701;

    private static ReadOnlySpan<byte> PngSignature => [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

    public static ImageInfo Read(ReadOnlySpan<byte> data)
    {
        try
        {
            if (data.StartsWith(PngSignature))
            {
                return ReadPng(data);
            }

            if (data.StartsWith("GIF8"u8))
            {
                return Create(ImagePartType.Gif, BinaryPrimitives.ReadUInt16LittleEndian(data[6..]), BinaryPrimitives.ReadUInt16LittleEndian(data[8..]));
            }

            if (data.StartsWith("BM"u8))
            {
                return Create(
                    ImagePartType.Bmp, BinaryPrimitives.ReadInt32LittleEndian(data[18..]), Math.Abs(BinaryPrimitives.ReadInt32LittleEndian(data[22..])));
            }

            if (data.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xD8]))
            {
                return ReadJpeg(data);
            }
        }
        catch (Exception exception) when (exception is ArgumentOutOfRangeException or IndexOutOfRangeException or OverflowException)
        {
            throw new InvalidDataException("The picture is damaged.", exception);
        }

        throw new InvalidDataException("The picture format is not supported. Use PNG, JPEG, GIF or BMP.");
    }

    private static ImageInfo ReadPng(ReadOnlySpan<byte> data)
    {
        var width = BinaryPrimitives.ReadInt32BigEndian(data[16..]);
        var height = BinaryPrimitives.ReadInt32BigEndian(data[20..]);
        var position = 8;
        while (position + 8 <= data.Length)
        {
            var length = BinaryPrimitives.ReadInt32BigEndian(data[position..]);
            var type = data.Slice(position + 4, 4);
            if (type.SequenceEqual("pHYs"u8) && data[position + 16] == 1)
            {
                return Create(
                    ImagePartType.Png,
                    width,
                    height,
                    BinaryPrimitives.ReadInt32BigEndian(data[(position + 8)..]) / InchesPerMeter,
                    BinaryPrimitives.ReadInt32BigEndian(data[(position + 12)..]) / InchesPerMeter);
            }

            if (type.SequenceEqual("IDAT"u8) || length < 0 || length > data.Length)
            {
                break;
            }

            position += length + 12;
        }

        return Create(ImagePartType.Png, width, height);
    }

    private static ImageInfo ReadJpeg(ReadOnlySpan<byte> data)
    {
        var (dpiX, dpiY) = (DefaultDpi, DefaultDpi);
        var position = 2;
        while (position + 4 <= data.Length)
        {
            var marker = data[position + 1];
            if (data[position] != 0xFF)
            {
                break;
            }

            if (marker == 0xFF)
            {
                position++;
                continue;
            }

            var segment = data[(position + 4)..];
            if (marker == 0xE0 && segment.StartsWith("JFIF\0"u8) && segment[7] is 1 or 2)
            {
                var scale = segment[7] == 2 ? 2.54 : 1;
                dpiX = BinaryPrimitives.ReadUInt16BigEndian(segment[8..]) * scale;
                dpiY = BinaryPrimitives.ReadUInt16BigEndian(segment[10..]) * scale;
            }

            // Start-of-frame markers, without the tables that use numbers from the same range.
            if (marker is >= 0xC0 and <= 0xCF and not (0xC4 or 0xC8 or 0xCC))
            {
                return Create(
                    ImagePartType.Jpeg, BinaryPrimitives.ReadUInt16BigEndian(segment[3..]), BinaryPrimitives.ReadUInt16BigEndian(segment[1..]), dpiX, dpiY);
            }

            position += BinaryPrimitives.ReadUInt16BigEndian(data[(position + 2)..]) + 2;
        }

        throw new InvalidDataException("The JPEG picture has no size.");
    }

    private static ImageInfo Create(PartTypeInfo type, int width, int height, double dpiX = DefaultDpi, double dpiY = DefaultDpi) =>
        width <= 0 || height <= 0
            ? throw new InvalidDataException("The picture has no size.")
            : new ImageInfo(type, width * PointsPerInch / Usable(dpiX), height * PointsPerInch / Usable(dpiY));

    private static double Usable(double dpi) => dpi < 1 ? DefaultDpi : dpi;
}
