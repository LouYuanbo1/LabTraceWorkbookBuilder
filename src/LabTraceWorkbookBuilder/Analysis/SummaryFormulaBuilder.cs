// -----------------------------------------------------------------------------
// File: Analysis/SummaryFormulaBuilder.cs
// Purpose: Builds local-window Excel formulas for the H5:H11 summary cells.
// -----------------------------------------------------------------------------

using System;
using System.Collections.Generic;
using System.Globalization;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Converts a summary rule and the corresponding data columns into an Excel
    /// formula. Window boundaries are chosen relative to the zero crossing.
    /// </summary>
    internal static class SummaryFormulaBuilder
    {
        /// <summary>
        /// Builds a formula for one summary cell. A missing crossing produces
        /// the Excel NA() formula.
        /// </summary>
        public static SummaryPlan Create(
            SummaryRule rule,
            IList<double?> zeroColumnValues,
            IList<double?> valueColumnValues,
            int firstDataRow)
        {
            if (rule == null)
                throw new ArgumentNullException("rule");
            if (zeroColumnValues == null)
                throw new ArgumentNullException("zeroColumnValues");
            if (valueColumnValues == null)
                throw new ArgumentNullException("valueColumnValues");
            if (zeroColumnValues.Count != valueColumnValues.Count)
                throw new ArgumentException("Колонки для поиска нулевого перехода должны иметь одинаковую длину.");

            int count = zeroColumnValues.Count;
            if (count < 3)
                throw new ArgumentException("Для выбора окна нужно не меньше трёх измерений.");

            ZeroCrossing crossing = CrossingLocator.Find(zeroColumnValues);
            if (crossing == null)
                return new SummaryPlan(rule, "=NA()", null, -1, -1);

            int firstIndex;
            int lastIndex;

            // H5 uses the average of up to ten values around the crossing.
            if (rule.Kind == SummaryKind.AverageNearestTen)
            {
                int windowSize = Math.Min(10, count);
                firstIndex = (int)Math.Floor(crossing.Position - 4.5);
                if (firstIndex < 0)
                    firstIndex = 0;
                if (firstIndex + windowSize > count)
                    firstIndex = Math.Max(0, count - windowSize);
                lastIndex = firstIndex + windowSize - 1;
            }
            // Two-point mode uses the adjacent samples around the crossing.
            else if (rule.Kind == SummaryKind.InterceptTwoPoints)
            {
                if (crossing.IsExact)
                {
                    if (crossing.ExactIndex < count - 1)
                    {
                        firstIndex = crossing.ExactIndex;
                        lastIndex = crossing.ExactIndex + 1;
                    }
                    else
                    {
                        firstIndex = crossing.ExactIndex - 1;
                        lastIndex = crossing.ExactIndex;
                    }
                }
                else
                {
                    firstIndex = crossing.LeftIndex;
                    lastIndex = crossing.RightIndex;
                }
            }
            // Three-point mode uses a small regression window around the crossing.
            else
            {
                int pivot = crossing.IsExact ? crossing.ExactIndex : crossing.LeftIndex;
                int windowSize = Math.Min(3, count);
                firstIndex = Math.Max(0, pivot - 1);
                if (firstIndex + windowSize > count)
                    firstIndex = Math.Max(0, count - windowSize);
                lastIndex = Math.Min(count - 1, firstIndex + windowSize - 1);
            }

            int firstRow = firstDataRow + firstIndex;
            int lastRow = firstDataRow + lastIndex;

            string formula;
            if (rule.Kind == SummaryKind.AverageNearestTen)
            {
                formula = "=AVERAGE(" + RangeAddress(rule.ValueColumn, firstRow, lastRow) + ")";
            }
            else
            {
                formula = "=INTERCEPT(" +
                          RangeAddress(rule.ValueColumn, firstRow, lastRow) + "," +
                          RangeAddress(rule.ZeroColumn, firstRow, lastRow) + ")";
            }

            return new SummaryPlan(rule, formula, crossing, firstIndex, lastIndex);
        }

        /// <summary>Formats a single-column A1-style range such as E12:E14.</summary>
        private static string RangeAddress(string column, int firstRow, int lastRow)
        {
            return column +
                   firstRow.ToString(CultureInfo.InvariantCulture) + ":" +
                   column + lastRow.ToString(CultureInfo.InvariantCulture);
        }
    }
}
