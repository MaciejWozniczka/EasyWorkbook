namespace EasyWorkbook;

/// <summary>When Excel calculates formulas.</summary>
public enum XlCalculation
{
    /// <summary>After each change.</summary>
    xlCalculationAutomatic = -4105,

    /// <summary>When the user asks for it.</summary>
    xlCalculationManual = -4135,

    /// <summary>After each change, except for data tables.</summary>
    xlCalculationSemiautomatic = 2,
}
