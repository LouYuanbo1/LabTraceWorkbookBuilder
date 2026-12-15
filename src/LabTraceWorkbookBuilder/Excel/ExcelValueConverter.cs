// -----------------------------------------------------------------------------
// File: Excel/ExcelValueConverter.cs
// Purpose: Safely converts COM cell values into finite double values.
// -----------------------------------------------------------------------------

using System.Runtime.InteropServices;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Converts values returned by Excel into numbers while rejecting error
    /// cells, nulls, and non-finite values.
    /// </summary>
    internal static class ExcelValueConverter
    {
        // Excel exposes worksheet errors as large negative integers.
        private const int ExcelErrorUpperBound = -2000000000;

        /// <summary>
        /// Tries to convert one COM value to a finite double. Strings are parsed
        /// with the shared NumberParser rules.
        /// </summary>
        public static bool TryGetNumber(object value, out double number)
        {
            number = 0.0;

            if (value == null || value is ErrorWrapper)
                return false;

            if (value is double)
            {
                number = (double)value;
            }
            else if (value is float)
            {
                number = (float)value;
            }
            else if (value is decimal)
            {
                number = (double)(decimal)value;
            }
            else if (value is int)
            {
                int integer = (int)value;
                if (integer < ExcelErrorUpperBound)
                    return false;
                number = integer;
            }
            else if (value is long)
            {
                long integer = (long)value;
                if (integer < ExcelErrorUpperBound)
                    return false;
                number = integer;
            }
            else if (value is short)
            {
                number = (short)value;
            }
            else if (value is byte)
            {
                number = (byte)value;
            }
            else if (value is string)
            {
                return NumberParser.TryParse((string)value, out number);
            }
            else
            {
                return false;
            }

            return NumberParser.IsFinite(number);
        }
    }
}
