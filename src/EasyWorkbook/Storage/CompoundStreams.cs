namespace EasyWorkbook.Storage;

/// <summary>Reads and writes whole streams of OLE containers, used by macros and encrypted files.</summary>
internal static class CompoundStreams
{
    public static byte[] ReadStream(this OpenMcdf.Storage storage, string name)
    {
        using var stream = storage.OpenStream(name);
        using var result = new MemoryStream();
        stream.CopyTo(result);
        return result.ToArray();
    }

    public static void WriteStream(this OpenMcdf.Storage storage, string name, byte[] data)
    {
        using var stream = storage.CreateStream(name);
        stream.Write(data);
    }
}
