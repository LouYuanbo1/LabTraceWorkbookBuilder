// -----------------------------------------------------------------------------
// File: Analysis/SummarySpecs.cs
// Purpose: Describes the H5:H11 summary-cell layout and its calculation plans.
// -----------------------------------------------------------------------------

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Window-selection and formula-generation modes used for summary cells.
    /// </summary>
    internal enum SummaryKind
    {
        AverageNearestTen,
        InterceptTwoPoints,
        InterceptThreePoints
    }

    /// <summary>
    /// Maps one summary cell to its zero-crossing column, value column, and
    /// calculation mode.
    /// </summary>
    internal sealed class SummaryRule
    {
        /// <summary>Row of the destination cell in column H.</summary>
        public int CellRow { get; private set; }

        /// <summary>Column whose zero crossing defines the local window.</summary>
        public string ZeroColumn { get; private set; }

        /// <summary>Column used by AVERAGE or as the Y range of INTERCEPT.</summary>
        public string ValueColumn { get; private set; }

        /// <summary>Window selection and formula-generation mode.</summary>
        public SummaryKind Kind { get; private set; }

        /// <summary>Creates a summary-cell rule.</summary>
        public SummaryRule(int cellRow, string zeroColumn, string valueColumn, SummaryKind kind)
        {
            CellRow = cellRow;
            ZeroColumn = zeroColumn;
            ValueColumn = valueColumn;
            Kind = kind;
        }
    }

    /// <summary>
    /// The cell layout of the supplied measurement template. H5:H11 are rebuilt for every data set.
    /// </summary>
    internal static class SummaryLayout
    {
        /// <summary>Average ten E values around the zero crossing of D.</summary>
        public static readonly SummaryRule H5 = new SummaryRule(5, "D", "E", SummaryKind.AverageNearestTen);

        /// <summary>INTERCEPT(D, E) over three points around the zero of E.</summary>
        public static readonly SummaryRule H6 = new SummaryRule(6, "E", "D", SummaryKind.InterceptThreePoints);

        /// <summary>INTERCEPT(T, W) over two points around the zero of W.</summary>
        public static readonly SummaryRule H7 = new SummaryRule(7, "W", "T", SummaryKind.InterceptTwoPoints);

        /// <summary>INTERCEPT(M, N) over two points around the zero of N.</summary>
        public static readonly SummaryRule H8 = new SummaryRule(8, "N", "M", SummaryKind.InterceptTwoPoints);

        /// <summary>INTERCEPT(K, Q) over two points around the zero of Q.</summary>
        public static readonly SummaryRule H9 = new SummaryRule(9, "Q", "K", SummaryKind.InterceptTwoPoints);

        /// <summary>INTERCEPT(W, X) over three points around the zero of X.</summary>
        public static readonly SummaryRule H10 = new SummaryRule(10, "X", "W", SummaryKind.InterceptThreePoints);

        /// <summary>INTERCEPT(T, X) over three points around the zero of X.</summary>
        public static readonly SummaryRule H11 = new SummaryRule(11, "X", "T", SummaryKind.InterceptThreePoints);
    }

    /// <summary>
    /// Formula and window metadata produced for one summary cell.
    /// </summary>
    internal sealed class SummaryPlan
    {
        /// <summary>Summary-cell rule used to build this plan.</summary>
        public SummaryRule Rule { get; private set; }

        /// <summary>Excel formula to write into the destination cell.</summary>
        public string Formula { get; private set; }

        /// <summary>Zero crossing used for the window, or null when none was found.</summary>
        public ZeroCrossing Crossing { get; private set; }

        /// <summary>First zero-based measurement index in the selected window.</summary>
        public int FirstIndex { get; private set; }

        /// <summary>Last zero-based measurement index in the selected window.</summary>
        public int LastIndex { get; private set; }

        /// <summary>True when a crossing and therefore a real formula were found.</summary>
        public bool HasCrossing
        {
            get { return Crossing != null; }
        }

        /// <summary>Creates a plan for one summary cell.</summary>
        public SummaryPlan(SummaryRule rule, string formula, ZeroCrossing crossing, int firstIndex, int lastIndex)
        {
            Rule = rule;
            Formula = formula;
            Crossing = crossing;
            FirstIndex = firstIndex;
            LastIndex = lastIndex;
        }
    }
}
