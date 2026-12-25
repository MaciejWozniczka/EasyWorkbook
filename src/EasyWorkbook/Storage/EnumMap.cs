namespace EasyWorkbook.Storage;

/// <summary>A two-way table between constants of the object model and values stored in files.</summary>
internal sealed class EnumMap<TModel, TFile>(params (TModel Model, TFile File)[] pairs)
    where TModel : struct, Enum
    where TFile : struct
{
    public TFile this[TModel value]
    {
        get
        {
            foreach (var (model, file) in pairs)
            {
                if (EqualityComparer<TModel>.Default.Equals(model, value))
                {
                    return file;
                }
            }

            throw new ArgumentOutOfRangeException(nameof(value), $"{value} is not supported here.");
        }
    }

    /// <summary>Returns the constant for a stored value, or the first pair when the value is missing or unknown.</summary>
    public TModel Read(TFile? value)
    {
        foreach (var (model, file) in pairs)
        {
            if (value is { } stored && EqualityComparer<TFile>.Default.Equals(file, stored))
            {
                return model;
            }
        }

        return pairs[0].Model;
    }
}
