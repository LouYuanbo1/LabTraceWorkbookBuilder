// -----------------------------------------------------------------------------
// File: Utilities/NumberParser.cs
// Purpose: Numeric parsing and finite-value checks shared by the application.
// -----------------------------------------------------------------------------

using System;
using System.Globalization;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Parses numbers from LabTrace text, command-line arguments, and Excel
    /// values. Invariant culture is tried first, then the current culture.
    /// </summary>
    internal static class NumberParser
    {
        /// <summary>
        /// Tries to parse a finite floating-point number. A comma-decimal fallback
        /// is accepted for manually entered values.
        /// </summary>
        public static bool TryParse(string text, out double value)
        {
            value = 0.0;
            if (text == null)
                return false;

            string candidate = text.Trim();
            if (candidate.Length == 0)
                return false;

            if (Double.TryParse(candidate, NumberStyles.Float, CultureInfo.InvariantCulture, out value) &&
                IsFinite(value))
            {
                return true;
            }

            if (Double.TryParse(candidate, NumberStyles.Float, CultureInfo.CurrentCulture, out value) &&
                IsFinite(value))
            {
                return true;
            }

            // LabTrace stores decimal points, but a comma is accepted as a fallback for manual input.
            string normalized = candidate.Replace(',', '.');
            if (!String.Equals(normalized, candidate, StringComparison.Ordinal) &&
                Double.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out value) &&
                IsFinite(value))
            {
                return true;
            }

            return false;
        }

        /// <summary>Returns true when the value is neither NaN nor infinity.</summary>
        public static bool IsFinite(double value)
        {
            return !Double.IsNaN(value) && !Double.IsInfinity(value);
        }
    }
}
