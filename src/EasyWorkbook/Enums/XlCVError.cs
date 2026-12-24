namespace EasyWorkbook;

/// <summary>Error values that a cell can hold.</summary>
public enum XlCVError
{
    /// <summary>#NULL!</summary>
    xlErrNull = 2000,

    /// <summary>#DIV/0!</summary>
    xlErrDiv0 = 2007,

    /// <summary>#VALUE!</summary>
    xlErrValue = 2015,

    /// <summary>#REF!</summary>
    xlErrRef = 2023,

    /// <summary>#NAME?</summary>
    xlErrName = 2029,

    /// <summary>#NUM!</summary>
    xlErrNum = 2036,

    /// <summary>#N/A</summary>
    xlErrNA = 2042,

    /// <summary>#GETTING_DATA</summary>
    xlErrGettingData = 2043,

    /// <summary>#SPILL!</summary>
    xlErrSpill = 2045,

    /// <summary>#CALC!</summary>
    xlErrCalc = 2050,
}
