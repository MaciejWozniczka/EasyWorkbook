namespace EasyWorkbook;

/// <summary>Tells whether formula results are up to date.</summary>
public enum XlCalculationState
{
    /// <summary>Results read from the file are current.</summary>
    xlDone = 0,

    /// <summary>Calculation is in progress. Never returned by this library.</summary>
    xlCalculating = 1,

    /// <summary>Cells changed; Excel recalculates when it opens the file.</summary>
    xlPending = 2,
}
