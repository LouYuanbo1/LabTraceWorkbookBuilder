// -----------------------------------------------------------------------------
// File: Models/ZeroCrossing.cs
// Purpose: Describes an exact or interpolated zero crossing in a data column.
// -----------------------------------------------------------------------------

using System;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Result of searching a column for a zero crossing. A crossing can be an
    /// exact sample value or an interpolation between two adjacent samples.
    /// </summary>
    internal sealed class ZeroCrossing
    {
        /// <summary>Index of the sample before the crossing, or the exact index.</summary>
        public int LeftIndex { get; private set; }

        /// <summary>Index of the sample after the crossing, or the exact index.</summary>
        public int RightIndex { get; private set; }

        /// <summary>Index of an exact zero; -1 when the crossing is interpolated.</summary>
        public int ExactIndex { get; private set; }

        /// <summary>Interpolated fraction between the left and right samples.</summary>
        public double Fraction { get; private set; }

        /// <summary>Zero-based fractional sample position of the crossing.</summary>
        public double Position { get; private set; }

        /// <summary>True when the crossing lies exactly on a sample value.</summary>
        public bool IsExact { get; private set; }

        /// <summary>Stability score; smaller values win when several crossings exist.</summary>
        public double Score { get; private set; }

        // Instances are created by the static factory methods below.
        private ZeroCrossing()
        {
        }

        /// <summary>
        /// Creates a crossing that lies exactly on the sample at the given index.
        /// </summary>
        public static ZeroCrossing AtExact(int index)
        {
            ZeroCrossing crossing = new ZeroCrossing();
            crossing.LeftIndex = index;
            crossing.RightIndex = index;
            crossing.ExactIndex = index;
            crossing.Fraction = 0.0;
            crossing.Position = index;
            crossing.IsExact = true;
            crossing.Score = 0.0;
            return crossing;
        }

        /// <summary>
        /// Creates an interpolated crossing between two adjacent samples with
        /// opposite signs.
        /// </summary>
        public static ZeroCrossing Between(int leftIndex, double leftValue, double rightValue)
        {
            ZeroCrossing crossing = new ZeroCrossing();
            crossing.LeftIndex = leftIndex;
            crossing.RightIndex = leftIndex + 1;
            crossing.ExactIndex = -1;
            crossing.Fraction = -leftValue / (rightValue - leftValue);
            crossing.Position = leftIndex + crossing.Fraction;
            crossing.IsExact = false;
            crossing.Score = Math.Abs(leftValue) + Math.Abs(rightValue);
            return crossing;
        }
    }
}
