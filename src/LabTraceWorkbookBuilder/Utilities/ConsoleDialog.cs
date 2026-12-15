// -----------------------------------------------------------------------------
// File: Utilities/ConsoleDialog.cs
// Purpose: Console prompts for numeric input required by the processing run.
// -----------------------------------------------------------------------------

using System;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Interactive console helpers. The first method always requires a value;
    /// the second one accepts Enter to keep a template-provided value.
    /// </summary>
    internal static class ConsoleDialog
    {
        /// <summary>
        /// Keeps asking until the user enters a positive finite number.
        /// </summary>
        public static double ReadPositiveNumber(string prompt, string retryMessage)
        {
            while (true)
            {
                Console.Write(prompt);
                string text = Console.ReadLine();
                if (text == null)
                    throw new InvalidOperationException("Ввод был прерван до получения значения.");

                double value;
                if (NumberParser.TryParse(text, out value) && value > 0.0 && NumberParser.IsFinite(value))
                    return value;

                Console.WriteLine(retryMessage);
            }
        }

        /// <summary>
        /// Resolves a positive number with a suggested default. An empty line
        /// returns the default value; any other input must be a positive number.
        /// </summary>
        public static double ReadPositiveNumberWithDefault(
            string prompt,
            double defaultValue,
            string retryMessage)
        {
            while (true)
            {
                Console.Write(prompt);
                string text = Console.ReadLine();
                if (text == null)
                    throw new InvalidOperationException("Ввод был прерван до получения значения.");

                text = text.Trim();
                if (text.Length == 0)
                    return defaultValue;

                double value;
                if (NumberParser.TryParse(text, out value) && value > 0.0 && NumberParser.IsFinite(value))
                    return value;

                Console.WriteLine(retryMessage);
            }
        }

        /// <summary>
        /// Reads a yes/no confirmation. An empty line returns defaultValue;
        /// y/yes/да/д and n/no/нет/н are accepted explicitly. Any other text
        /// prints retryMessage and asks again.
        /// </summary>
        public static bool ReadConfirmationWithDefault(
            string prompt,
            bool defaultValue,
            string retryMessage)
        {
            while (true)
            {
                Console.Write(prompt);
                string text = Console.ReadLine();
                if (text == null)
                    throw new InvalidOperationException("Ввод был прерван до получения значения.");

                text = text.Trim();
                if (text.Length == 0)
                    return defaultValue;
                if (IsYes(text))
                    return true;
                if (IsNo(text))
                    return false;

                Console.WriteLine(retryMessage);
            }
        }

        private static bool IsYes(string value)
        {
            return String.Equals(value, "y", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "yes", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "д", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "да", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "1", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsNo(string value)
        {
            return String.Equals(value, "n", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "no", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "н", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "нет", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "0", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(value, "false", StringComparison.OrdinalIgnoreCase);
        }
    }
}
