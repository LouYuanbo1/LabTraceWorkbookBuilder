// -----------------------------------------------------------------------------
// File: Excel/SheetNames.cs
// Purpose: Validates C=... worksheet names and creates unique result names.
// -----------------------------------------------------------------------------

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Recognizes template worksheet names that contain C=number. The name may
    /// have an arbitrary Unicode prefix, such as the Cyrillic "лицо " prefix or
    /// Chinese text, and an optional Excel duplicate suffix such as " (2)".
    /// The C may be Latin or Cyrillic and the decimal separator may be a dot or
    /// a comma.
    /// </summary>
    internal static class OpticalSheetName
    {
        // The pattern searches anywhere in the name so Unicode prefixes are
        // accepted. The negative lookbehind only rejects an ASCII letter or
        // digit immediately before C, which avoids treating "ABC=0.7" as C=0.7
        // while still allowing Cyrillic and Chinese prefixes.
        private static readonly Regex CValuePattern = new Regex(
            @"(?<![0-9A-Za-z])(?:C|С)\s*=\s*(?<value>[0-9]+(?:[.,][0-9]+)?)(?:\s*\(\d+\))?\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>Returns true for a supported C=number worksheet name.</summary>
        public static bool IsMatch(string sheetName)
        {
            double value;
            return TryGetValue(sheetName, out value);
        }

        /// <summary>
        /// Extracts the numeric C value from a supported worksheet name. Returns
        /// false when the name does not contain C=number. A trailing duplicate
        /// suffix such as " (2)" is ignored.
        /// </summary>
        public static bool TryGetValue(string sheetName, out double value)
        {
            value = 0.0;
            if (sheetName == null)
                return false;

            Match match = CValuePattern.Match(sheetName.Trim());
            if (!match.Success)
                return false;

            return NumberParser.TryParse(match.Groups["value"].Value, out value);
        }

        /// <summary>
        /// Extracts the template prefix up to and including C=, for example
        /// "лицо C=" or "C=". A duplicate suffix such as " (2)" is not included
        /// because generated result names are built from the prefix and the new
        /// H14 value.
        /// </summary>
        public static string GetPrefix(string sheetName)
        {
            if (sheetName == null)
                throw new ArgumentNullException("sheetName");

            string text = sheetName.Trim();
            Match match = CValuePattern.Match(text);
            if (!match.Success)
                throw new ArgumentException("Имя листа шаблона не содержит C=число.", "sheetName");

            int equalsIndex = text.IndexOf('=', match.Index);
            if (equalsIndex <= 0)
                throw new ArgumentException("Имя листа шаблона не содержит C=число.", "sheetName");

            return text.Substring(0, equalsIndex).Trim() + "=";
        }
    }

    /// <summary>
    /// Builds worksheet names for generated results and makes them unique
    /// within the workbook.
    /// </summary>
    internal static class SheetNames
    {
        /// <summary>
        /// Formats the result sheet name from the template prefix and the
        /// rounded H14 value.
        /// </summary>
        public static string BuildValueSheetName(string prefix, double value)
        {
            if (!NumberParser.IsFinite(value))
                throw new ArgumentException("Значение для имени листа должно быть конечным числом.", "value");

            string number = Math.Round(value, 2, MidpointRounding.AwayFromZero)
                .ToString("0.##", CultureInfo.InvariantCulture);
            return prefix + number;
        }

        /// <summary>
        /// Returns a valid unique worksheet name, truncating the base name and
        /// adding a numeric suffix when necessary.
        /// </summary>
        public static string MakeUnique(IList<string> existingNames, string baseName)
        {
            string cleanName = Sanitize(baseName);
            if (cleanName.Length == 0)
                cleanName = "Sheet";

            string candidate = TrimToLength(cleanName, 31);
            int suffix = 2;

            while (Contains(existingNames, candidate))
            {
                string tail = " (" + suffix.ToString(CultureInfo.InvariantCulture) + ")";
                string stem = TrimToLength(cleanName, 31 - tail.Length);
                candidate = stem + tail;
                suffix++;
            }

            return candidate;
        }

        /// <summary>
        /// Removes characters that Excel does not allow in worksheet names.
        /// </summary>
        private static string Sanitize(string value)
        {
            if (value == null)
                return String.Empty;

            StringBuilder builder = new StringBuilder(value.Length);
            char[] invalidCharacters = new char[] { ':', '\\', '/', '?', '*', '[', ']' };

            for (int i = 0; i < value.Length; i++)
            {
                char current = value[i];
                bool invalid = false;
                for (int j = 0; j < invalidCharacters.Length; j++)
                {
                    if (current == invalidCharacters[j])
                    {
                        invalid = true;
                        break;
                    }
                }

                if (!invalid)
                    builder.Append(current);
            }

            string result = builder.ToString().Trim();
            while (result.EndsWith("'", StringComparison.Ordinal))
                result = result.Substring(0, result.Length - 1);
            return result;
        }

        /// <summary>Truncates a worksheet name to the requested length.</summary>
        private static string TrimToLength(string value, int maxLength)
        {
            if (maxLength <= 0)
                return String.Empty;
            if (value.Length <= maxLength)
                return value;
            return value.Substring(0, maxLength);
        }

        /// <summary>Checks names using Excel's case-insensitive comparison.</summary>
        private static bool Contains(IList<string> names, string candidate)
        {
            for (int i = 0; i < names.Count; i++)
            {
                if (String.Equals(names[i], candidate, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }
    }
}
