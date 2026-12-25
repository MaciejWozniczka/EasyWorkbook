namespace EasyWorkbook.Storage;

/// <summary>Converts error values to and from the text stored in files.</summary>
internal static class ErrorText
{
    private static readonly Dictionary<XlCVError, string> Texts = new()
    {
        [XlCVError.xlErrNull] = "#NULL!",
        [XlCVError.xlErrDiv0] = "#DIV/0!",
        [XlCVError.xlErrValue] = "#VALUE!",
        [XlCVError.xlErrRef] = "#REF!",
        [XlCVError.xlErrName] = "#NAME?",
        [XlCVError.xlErrNum] = "#NUM!",
        [XlCVError.xlErrNA] = "#N/A",
        [XlCVError.xlErrGettingData] = "#GETTING_DATA",
        [XlCVError.xlErrSpill] = "#SPILL!",
        [XlCVError.xlErrCalc] = "#CALC!",
    };

    private static readonly Dictionary<string, XlCVError> Values = Texts.ToDictionary(pair => pair.Value, pair => pair.Key);

    public static string Format(XlCVError error) => Texts[error];

    public static XlCVError Parse(string text) => Values.GetValueOrDefault(text, XlCVError.xlErrValue);
}
