namespace EasyWorkbook;

/// <summary>How a drawing reacts when cells under it move.</summary>
public enum XlPlacement
{
    /// <summary>Moves and changes size with the cells.</summary>
    xlMoveAndSize = 1,

    /// <summary>Moves with the cells.</summary>
    xlMove = 2,

    /// <summary>Stays in place.</summary>
    xlFreeFloating = 3,
}
