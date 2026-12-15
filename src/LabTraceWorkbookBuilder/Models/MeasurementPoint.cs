// -----------------------------------------------------------------------------
// File: Models/MeasurementPoint.cs
// Purpose: Represents one valid measurement row from the LabTrace export.
// -----------------------------------------------------------------------------

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// One row read from the LabTrace text export.
    /// </summary>
    internal sealed class MeasurementPoint
    {
        /// <summary>Voltage value from the first data column.</summary>
        public double Voltage;

        /// <summary>Current value from the second data column.</summary>
        public double Current;

        /// <summary>Optional time value from the third data column.</summary>
        public double? Time;
    }
}
