namespace EasyWorkbook;

/// <summary>File formats supported by Workbook.SaveAs.</summary>
public enum XlFileFormat
{
    /// <summary>Workbook without macros (.xlsx).</summary>
    xlOpenXMLWorkbook = 51,

    /// <summary>Workbook with macros (.xlsm).</summary>
    xlOpenXMLWorkbookMacroEnabled = 52,

    /// <summary>Template with macros (.xltm).</summary>
    xlOpenXMLTemplateMacroEnabled = 53,

    /// <summary>Template without macros (.xltx).</summary>
    xlOpenXMLTemplate = 54,
}
