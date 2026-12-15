// -----------------------------------------------------------------------------
// File: IO/MeasurementFileReader.cs
// Purpose: Reads valid measurement rows from a LabTrace text export.
// -----------------------------------------------------------------------------

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Reads only data rows. The LabTrace service line and column headings are ignored.
    /// </summary>
    internal static class MeasurementFileReader
    {
        /// <summary>
        /// Reads all valid measurement rows from the file. Non-data lines such as
        /// the service line, headings, and blank lines are ignored.
        /// </summary>
        public static List<MeasurementPoint> Load(string path)
        {
            if (!File.Exists(path))
                throw new FileNotFoundException("Файл измерений не найден.", path);

            string[] lines = File.ReadAllLines(path, Encoding.UTF8);
            List<MeasurementPoint> points = new List<MeasurementPoint>();

            for (int i = 0; i < lines.Length; i++)
            {
                MeasurementPoint point = TryReadLine(lines[i]);
                if (point != null)
                    points.Add(point);
            }

            if (points.Count < 3)
            {
                throw new InvalidDataException(
                    "В файле измерений найдено меньше трёх корректных строк с напряжением и током.");
            }

            return points;
        }

        /// <summary>
        /// Parses one tab-separated data line. Returns null for a non-data line
        /// or a line whose first two fields are not valid numbers.
        /// </summary>
        private static MeasurementPoint TryReadLine(string line)
        {
            if (line == null)
                return null;

            line = line.Trim();
            if (line.Length == 0)
                return null;

            string[] fields = line.Split(new char[] { '\t' }, StringSplitOptions.None);
            if (fields.Length < 2)
                return null;

            double voltage;
            double current;
            if (!NumberParser.TryParse(fields[0], out voltage) ||
                !NumberParser.TryParse(fields[1], out current))
            {
                return null;
            }

            MeasurementPoint point = new MeasurementPoint();
            point.Voltage = voltage;
            point.Current = current;

            double time;
            if (fields.Length >= 3 && NumberParser.TryParse(fields[2], out time))
                point.Time = time;
            else
                point.Time = null;

            return point;
        }
    }
}
