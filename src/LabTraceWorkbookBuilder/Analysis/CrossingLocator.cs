// -----------------------------------------------------------------------------
// File: Analysis/CrossingLocator.cs
// Purpose: Finds the most stable zero crossing in a sequence of samples.
// -----------------------------------------------------------------------------

using System;
using System.Collections.Generic;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Searches a nullable numeric column for exact or interpolated zero
    /// crossings. A missing value breaks the search for that pair of samples.
    /// </summary>
    internal static class CrossingLocator
    {
        /// <summary>
        /// Returns the best zero crossing, or null when no crossing exists.
        /// Exact zeros are preferred; among interpolated crossings, the pair
        /// closest to zero wins.
        /// </summary>
        public static ZeroCrossing Find(IList<double?> values)
        {
            if (values == null)
                throw new ArgumentNullException("values");

            ZeroCrossing best = null;

            for (int i = 0; i < values.Count - 1; i++)
            {
                if (!values[i].HasValue || !values[i + 1].HasValue)
                    continue;

                double left = values[i].Value;
                double right = values[i + 1].Value;
                ZeroCrossing candidate = null;

                if (left == 0.0)
                {
                    candidate = ZeroCrossing.AtExact(i);
                }
                else if (right == 0.0)
                {
                    candidate = ZeroCrossing.AtExact(i + 1);
                }
                else if ((left < 0.0 && right > 0.0) || (left > 0.0 && right < 0.0))
                {
                    candidate = ZeroCrossing.Between(i, left, right);
                }

                // When several crossings exist, the one closest to zero is the most stable.
                if (candidate != null && (best == null || candidate.Score < best.Score))
                    best = candidate;
            }

            int lastIndex = values.Count - 1;
            if (lastIndex >= 0 && values[lastIndex].HasValue && values[lastIndex].Value == 0.0)
            {
                ZeroCrossing lastExact = ZeroCrossing.AtExact(lastIndex);
                if (best == null || lastExact.Score < best.Score)
                    best = lastExact;
            }

            return best;
        }
    }
}
