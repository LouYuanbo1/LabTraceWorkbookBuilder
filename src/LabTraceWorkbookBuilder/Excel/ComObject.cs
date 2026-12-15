// -----------------------------------------------------------------------------
// File: Excel/ComObject.cs
// Purpose: Best-effort release of COM objects created during Excel automation.
// -----------------------------------------------------------------------------

using System;
using System.Runtime.InteropServices;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Small wrapper around Marshal.ReleaseComObject with defensive checks.
    /// </summary>
    internal static class ComObject
    {
        /// <summary>
        /// Releases a COM object when it is non-null and actually represents a
        /// COM instance. Cleanup errors are ignored because the process is
        /// usually shutting down.
        /// </summary>
        public static void Release(object value)
        {
            if (value == null)
                return;
            if (!Marshal.IsComObject(value))
                return;

            try
            {
                Marshal.ReleaseComObject(value);
            }
            catch
            {
                // COM cleanup is best effort; the application is quitting.
            }
        }
    }
}
