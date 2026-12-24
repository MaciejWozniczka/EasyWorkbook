namespace EasyWorkbook;

/// <summary>Kind of a module in a macro project.</summary>
public enum vbext_ComponentType
{
    /// <summary>Standard module.</summary>
    vbext_ct_StdModule = 1,

    /// <summary>Class module.</summary>
    vbext_ct_ClassModule = 2,

    /// <summary>Form.</summary>
    vbext_ct_MSForm = 3,

    /// <summary>Module of the workbook or of a sheet.</summary>
    vbext_ct_Document = 100,
}
