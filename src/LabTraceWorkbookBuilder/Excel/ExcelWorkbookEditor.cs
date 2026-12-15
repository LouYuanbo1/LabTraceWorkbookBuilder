// -----------------------------------------------------------------------------
// File: Excel/ExcelWorkbookEditor.cs
// Purpose: Owns the Excel COM session and performs all workbook edits.
// -----------------------------------------------------------------------------

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Keeps all late-bound Excel calls in one place and owns the created Excel process.
    /// </summary>
    internal sealed class ExcelWorkbookEditor : IDisposable
    {
        // First row that contains measurement data on every C= worksheet.
        public const int DataStartRow = 3;

        // Excel's xlCalculationAutomatic enum value.
        private const int XlCalculationAutomatic = -4105;

        // Custom worksheet property used to mark sheets created by this program.
        private const string ResultSheetMarker = "LabTraceWorkbookBuilderResult";

        // Matches $A$4:$A$201 style ranges in chart series formulas.
        private static readonly Regex JvRangeEndPattern = new Regex(
            @"(\$[AE]\$)(\d+)(:\$[AE]\$)(\d+)",
            RegexOptions.Compiled);

        private object _applicationObject;
        private dynamic _application;
        private object _workbookObject;
        private dynamic _workbook;
        private object _worksheetsObject;
        private dynamic _worksheets;
        private object _dataSheetObject;
        private dynamic _dataSheet;
        private string _sheetNamePrefix;
        private string _templateSheetName;
        private bool _workbookOpen;
        private bool _disposed;

        /// <summary>
        /// Name of the worksheet selected as the template by the most recent
        /// template lookup. Null before a lookup or when no template was found.
        /// </summary>
        public string TemplateSheetName { get { return _templateSheetName; } }

        /// <summary>
        /// Opens the workbook in read-write mode for normal measurement processing.
        /// </summary>
        public ExcelWorkbookEditor(string workbookPath)
            : this(workbookPath, false)
        {
        }

        /// <summary>
        /// Opens the workbook in the requested mode. A read-only instance is
        /// used to inspect template values and chart-axis settings without
        /// modifying the workbook.
        /// </summary>
        public ExcelWorkbookEditor(string workbookPath, bool readOnly)
        {
            try
            {
                Type excelType = Type.GetTypeFromProgID("Excel.Application");
                if (excelType == null)
                {
                    throw new InvalidOperationException(
                        "Не найдено приложение Microsoft Excel. Для работы нужна настольная версия Excel.");
                }

                _applicationObject = Activator.CreateInstance(excelType);
                _application = _applicationObject;
                _application.Visible = false;
                _application.DisplayAlerts = false;
                _application.ScreenUpdating = false;
                _application.EnableEvents = false;

                _workbookObject = _application.Workbooks.Open(
                    workbookPath,
                    0,
                    readOnly,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    true,
                    Type.Missing,
                    Type.Missing,
                    false,
                    false,
                    Type.Missing,
                    false,
                    true,
                    Type.Missing);

                _workbook = _workbookObject;
                _workbookOpen = true;
                _worksheetsObject = _workbook.Worksheets;
                _worksheets = _worksheetsObject;
            }
            catch
            {
                Dispose();
                throw;
            }
        }

        /// <summary>
        /// Reads H1 and H4 from the template C= worksheet. The template is the
        /// last C= worksheet that was not created by an earlier program run.
        /// </summary>
        public void ReadTemplateInputs(out double? area, out double? jeqe)
        {
            if (_worksheets == null)
                throw new InvalidOperationException("Книга Excel не открыта.");

            object templateObject = FindTemplateWorksheetObject();
            if (templateObject == null)
                throw new InvalidDataException("В книге Excel не найден лист шаблона C=число.");

            try
            {
                dynamic templateSheet = templateObject;
                area = ReadNumberFromSheet(templateSheet, "H1");
                jeqe = ReadNumberFromSheet(templateSheet, "H4");
            }
            finally
            {
                ComObject.Release(templateObject);
            }
        }

        /// <summary>
        /// Reads one cell from the given worksheet and converts it to a number.
        /// </summary>
        private static double? ReadNumberFromSheet(dynamic sheet, string address)
        {
            object rangeObject = sheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                object raw = range.Value2;
                double number;
                return ExcelValueConverter.TryGetNumber(raw, out number) ? (double?)number : null;
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>
        /// Returns the last supported C= worksheet that is not marked as a
        /// program result. Supported names may contain a prefix and a duplicate
        /// suffix; OpticalSheetName defines the exact pattern. The caller owns
        /// the returned COM reference.
        /// </summary>
        private object FindTemplateWorksheetObject()
        {
            _templateSheetName = null;
            int sheetCount = Convert.ToInt32(_worksheets.Count, CultureInfo.InvariantCulture);
            for (int i = sheetCount; i >= 1; i--)
            {
                object sheetObject = _worksheets[i];
                try
                {
                    dynamic sheet = sheetObject;
                    string name = Convert.ToString(sheet.Name, CultureInfo.InvariantCulture);
                    if (OpticalSheetName.IsMatch(name) && !IsResultSheet(sheet))
                    {
                        _templateSheetName = name;
                        return sheetObject;
                    }
                }
                catch
                {
                    // Skip an inaccessible sheet and continue searching.
                }

                ComObject.Release(sheetObject);
            }

            return null;
        }

        /// <summary>
        /// Returns true when the worksheet carries the custom marker written by
        /// MarkDataSheetAsResult.
        /// </summary>
        private static bool IsResultSheet(dynamic sheet)
        {
            object propertiesObject = null;
            try
            {
                propertiesObject = sheet.CustomProperties;
                dynamic properties = propertiesObject;
                int count = Convert.ToInt32(properties.Count, CultureInfo.InvariantCulture);
                for (int i = 1; i <= count; i++)
                {
                    object propertyObject = properties[i];
                    try
                    {
                        dynamic property = propertyObject;
                        string name = Convert.ToString(property.Name, CultureInfo.InvariantCulture);
                        if (String.Equals(name, ResultSheetMarker, StringComparison.OrdinalIgnoreCase))
                            return true;
                    }
                    finally
                    {
                        ComObject.Release(propertyObject);
                    }
                }
            }
            catch
            {
                return false;
            }
            finally
            {
                ComObject.Release(propertiesObject);
            }

            return false;
        }

        /// <summary>
        /// Marks the newly created sheet so later runs do not use it as a template.
        /// </summary>
        private void MarkDataSheetAsResult()
        {
            object propertiesObject = null;
            try
            {
                propertiesObject = _dataSheet.CustomProperties;
                dynamic properties = propertiesObject;
                int count = Convert.ToInt32(properties.Count, CultureInfo.InvariantCulture);
                for (int i = 1; i <= count; i++)
                {
                    object propertyObject = properties[i];
                    try
                    {
                        dynamic property = propertyObject;
                        string name = Convert.ToString(property.Name, CultureInfo.InvariantCulture);
                        if (String.Equals(name, ResultSheetMarker, StringComparison.OrdinalIgnoreCase))
                            return;
                    }
                    finally
                    {
                        ComObject.Release(propertyObject);
                    }
                }

                properties.Add(ResultSheetMarker, "true");
            }
            catch (Exception exception)
            {
                throw new InvalidOperationException(
                    "Не удалось пометить новый лист как результат программы.", exception);
            }
            finally
            {
                ComObject.Release(propertiesObject);
            }
        }

        /// <summary>
        /// Returns true when the template contains at least one J-V chart whose
        /// Y axis has both limits fixed. This identifies manually scaled J-V
        /// views without relying on their localized names or positions.
        /// </summary>
        public bool TemplateHasFixedJvCharts()
        {
            if (_worksheets == null)
                throw new InvalidOperationException("Книга Excel не открыта.");

            object templateObject = FindTemplateWorksheetObject();
            if (templateObject == null)
                throw new InvalidDataException("В книге Excel не найден лист шаблона C=число.");

            try
            {
                dynamic templateSheet = templateObject;
                return FindOrScaleFixedJvCharts(templateSheet, false, 0.0);
            }
            finally
            {
                ComObject.Release(templateObject);
            }
        }

        /// <summary>
        /// Recalculates the local Y range of every J-V chart whose Y axis is
        /// fully fixed and lets Excel auto-scale those charts' X axes. Charts
        /// with automatic or partially automatic Y axes, and dark-data charts,
        /// remain untouched.
        /// </summary>
        public bool RescaleJvCharts(double h5)
        {
            if (!(h5 > 0.0) || !NumberParser.IsFinite(h5))
                return false;
            if (_dataSheet == null)
                throw new InvalidOperationException("Рабочий лист ещё не создан.");

            return FindOrScaleFixedJvCharts(_dataSheet, true, h5);
        }

        /// <summary>
        /// Finds all charts with a J-V series and a fully fixed Y axis. In
        /// detection mode it only reports whether at least one exists; in
        /// scaling mode it applies the new local scale to every match.
        /// </summary>
        private static bool FindOrScaleFixedJvCharts(dynamic sheet, bool scale, double h5)
        {
            int matchCount = 0;
            object chartObjectsObject = null;
            try
            {
                chartObjectsObject = sheet.ChartObjects();
                dynamic chartObjects = chartObjectsObject;
                int chartCount = Convert.ToInt32(chartObjects.Count, CultureInfo.InvariantCulture);

                for (int i = 1; i <= chartCount; i++)
                {
                    object chartObjectObject = chartObjects[i];
                    try
                    {
                        dynamic chartObject = chartObjectObject;
                        object chartObjectValue = chartObject.Chart;
                        try
                        {
                            dynamic chart = chartObjectValue;
                            if (!IsFixedJvChart(chart))
                                continue;

                            if (scale)
                                SetJvChartScale(chart, h5);

                            matchCount++;
                        }
                        finally
                        {
                            ComObject.Release(chartObjectValue);
                        }
                    }
                    finally
                    {
                        ComObject.Release(chartObjectObject);
                    }
                }
            }
            finally
            {
                ComObject.Release(chartObjectsObject);
            }

            return matchCount > 0;
        }

        /// <summary>
        /// Checks that a chart contains a J-V series and that both Y-axis limits
        /// are currently fixed.
        /// </summary>
        private static bool IsFixedJvChart(dynamic chart)
        {
            bool hasJv = false;
            object seriesCollectionObject = null;
            try
            {
                seriesCollectionObject = chart.SeriesCollection();
                dynamic seriesCollection = seriesCollectionObject;
                int seriesCount = Convert.ToInt32(seriesCollection.Count, CultureInfo.InvariantCulture);

                for (int i = 1; i <= seriesCount; i++)
                {
                    object seriesObject = seriesCollection[i];
                    try
                    {
                        dynamic series = seriesObject;
                        string name = Convert.ToString(series.Name, CultureInfo.InvariantCulture);
                        if (String.Equals(name, "J-V", StringComparison.OrdinalIgnoreCase))
                        {
                            hasJv = true;
                            break;
                        }
                    }
                    finally
                    {
                        ComObject.Release(seriesObject);
                    }
                }
            }
            finally
            {
                ComObject.Release(seriesCollectionObject);
            }

            if (!hasJv)
                return false;

            object yAxisObject = null;
            try
            {
                yAxisObject = chart.Axes(2, 1);
                dynamic yAxis = yAxisObject;
                bool minimumAuto = (bool)yAxis.MinimumScaleIsAuto;
                bool maximumAuto = (bool)yAxis.MaximumScaleIsAuto;
                return !minimumAuto && !maximumAuto;
            }
            finally
            {
                ComObject.Release(yAxisObject);
            }
        }

        /// <summary>
        /// Sets the local Y range around H5 and lets Excel auto-scale the X axis.
        /// The factors preserve the template idea of a zoomed view around Jsc.
        /// </summary>
        private static void SetJvChartScale(dynamic chart, double h5)
        {
            object yAxisObject = null;
            try
            {
                yAxisObject = chart.Axes(2, 1);
                dynamic yAxis = yAxisObject;
                yAxis.MinimumScaleIsAuto = false;
                yAxis.MaximumScaleIsAuto = false;
                yAxis.MinimumScale = h5 * 0.9;
                yAxis.MaximumScale = h5 * 1.02;
                yAxis.MajorUnitIsAuto = true;
            }
            finally
            {
                ComObject.Release(yAxisObject);
            }

            object xAxisObject = null;
            try
            {
                xAxisObject = chart.Axes(1, 1);
                dynamic xAxis = xAxisObject;
                xAxis.MinimumScaleIsAuto = true;
                xAxis.MaximumScaleIsAuto = true;
                xAxis.MajorUnitIsAuto = true;
            }
            finally
            {
                ComObject.Release(xAxisObject);
            }
        }

        /// <summary>
        /// Copies the template worksheet to the end of the workbook, marks it as
        /// a program result, clears the previous measurement data, writes the
        /// measurements and the two numeric inputs, and rebuilds the D:F formula
        /// arrays. Rows 1 and 2 are preserved.
        /// </summary>
        public void PrepareMeasurementSheet(IList<MeasurementPoint> points, double area, double jeqe)
        {
            if (points == null || points.Count < 3)
                throw new ArgumentException("Нужно не меньше трёх точек измерений.", "points");
            if (!(area > 0.0) || !NumberParser.IsFinite(area))
                throw new ArgumentException("Площадь должна быть положительным числом.", "area");
            if (!(jeqe > 0.0) || !NumberParser.IsFinite(jeqe))
                throw new ArgumentException("JEQE должен быть положительным числом.", "jeqe");

            int sheetCount = Convert.ToInt32(_worksheets.Count, CultureInfo.InvariantCulture);
            if (sheetCount < 1)
                throw new InvalidDataException("В книге Excel нет листов.");

            object templateObject = null;
            object lastSheetObject = null;
            try
            {
                templateObject = FindTemplateWorksheetObject();
                if (templateObject == null)
                    throw new InvalidDataException("В книге Excel не найден лист шаблона C=число.");

                dynamic templateSheet = templateObject;
                string templateName = Convert.ToString(templateSheet.Name, CultureInfo.InvariantCulture);

                if (!OpticalSheetName.IsMatch(templateName))
                {
                    throw new InvalidDataException(
                        "Последний лист книги «" + templateName + "» не соответствует шаблону «C=число».");
                }

                _sheetNamePrefix = OpticalSheetName.GetPrefix(templateName);

                lastSheetObject = _worksheets[sheetCount];
                templateSheet.Copy(Type.Missing, lastSheetObject);
            }
            finally
            {
                ComObject.Release(lastSheetObject);
                ComObject.Release(templateObject);
            }

            _dataSheetObject = _worksheets[sheetCount + 1];
            _dataSheet = _dataSheetObject;
            MarkDataSheetAsResult();

            string temporaryName = SheetNames.MakeUnique(
                GetWorksheetNames(),
                "tmp_" + DateTime.Now.ToString("HHmmssfff", CultureInfo.InvariantCulture));
            _dataSheet.Name = temporaryName;

            int lastRow = DataStartRow + points.Count - 1;
            int clearThrough = Math.Max(1000, lastRow + 20);
            string clearLast = clearThrough.ToString(CultureInfo.InvariantCulture);

            ClearRange("A" + DataStartRow.ToString(CultureInfo.InvariantCulture) + ":C" + clearLast);
            ClearRange("D" + DataStartRow.ToString(CultureInfo.InvariantCulture) + ":F" + clearLast);

            SetValue("H1", area);
            SetValue("H4", jeqe);

            object[,] data = new object[points.Count, 3];
            for (int i = 0; i < points.Count; i++)
            {
                data[i, 0] = points[i].Voltage;
                data[i, 1] = points[i].Current;
                data[i, 2] = points[i].Time.HasValue ? (object)points[i].Time.Value : null;
            }

            string first = DataStartRow.ToString(CultureInfo.InvariantCulture);
            string last = lastRow.ToString(CultureInfo.InvariantCulture);
            SetValues("A" + first + ":C" + last, data);

            SetArrayFormula("D" + first + ":D" + last, "=A" + first + ":A" + last);
            SetArrayFormula("E" + first + ":E" + last, "=(-1)*B" + first + ":B" + last + "/H1");
            SetArrayFormula("F" + first + ":F" + last, "=A" + first + ":A" + last + "*E" + first + ":E" + last);

            try
            {
                AlignJvChartRanges(lastRow);
            }
            catch (Exception exception)
            {
                Console.WriteLine(
                    "Предупреждение: не удалось обновить диапазоны графиков (" + exception.Message + ").");
            }

            Recalculate();
        }

        /// <summary>Forces a full Excel recalculation.</summary>
        public void Recalculate()
        {
            _application.Calculation = XlCalculationAutomatic;
            _application.CalculateFullRebuild();
        }

        /// <summary>
        /// Reads one column of a sheet range as nullable numbers. Error cells,
        /// blanks, and non-numeric values become null entries.
        /// </summary>
        public List<double?> ReadColumn(string column, int firstRow, int lastRow)
        {
            if (lastRow < firstRow)
                throw new ArgumentException("Некорректные границы столбца.");

            int expected = lastRow - firstRow + 1;
            string address = column +
                             firstRow.ToString(CultureInfo.InvariantCulture) + ":" +
                             column + lastRow.ToString(CultureInfo.InvariantCulture);

            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                object raw = range.Value2;
                List<double?> values = new List<double?>(expected);

                Array block = raw as Array;
                if (block == null)
                {
                    if (expected != 1)
                        throw new InvalidOperationException("Excel вернул неожиданный формат диапазона " + address + ".");

                    double number;
                    values.Add(ExcelValueConverter.TryGetNumber(raw, out number) ? (double?)number : null);
                    return values;
                }

                int rowLower = block.GetLowerBound(0);
                int rowUpper = block.GetUpperBound(0);

                if (block.Rank == 2)
                {
                    int columnLower = block.GetLowerBound(1);
                    for (int i = 0; i < expected; i++)
                    {
                        if (rowLower + i > rowUpper)
                        {
                            values.Add(null);
                            continue;
                        }

                        object cellValue = block.GetValue(rowLower + i, columnLower);
                        double number;
                        values.Add(ExcelValueConverter.TryGetNumber(cellValue, out number) ? (double?)number : null);
                    }
                }
                else
                {
                    for (int i = 0; i < expected; i++)
                    {
                        if (rowLower + i > rowUpper)
                        {
                            values.Add(null);
                            continue;
                        }

                        double number;
                        values.Add(ExcelValueConverter.TryGetNumber(block.GetValue(rowLower + i), out number)
                            ? (double?)number
                            : null);
                    }
                }

                return values;
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>Writes a formula into one of the H summary cells.</summary>
        public void WriteFormula(int cellRow, string formula)
        {
            if (cellRow <= 0)
                throw new ArgumentOutOfRangeException("cellRow");

            SetFormula("H" + cellRow.ToString(CultureInfo.InvariantCulture), formula);
        }

        /// <summary>
        /// Reads one cell and returns true when it contains a finite number.
        /// </summary>
        public bool TryReadNumber(string address, out double value)
        {
            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                object raw = range.Value2;
                return ExcelValueConverter.TryGetNumber(raw, out value);
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>
        /// Returns the displayed cell text, including an Excel error such as
        /// #N/A, for user-facing diagnostics.
        /// </summary>
        public string ReadDisplayText(string address)
        {
            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                return Convert.ToString(range.Text, CultureInfo.InvariantCulture);
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>
        /// Sets the unique result worksheet name based on the rounded H14 value.
        /// </summary>
        public string NameDataSheet(double lightValue)
        {
            if (_dataSheet == null)
                throw new InvalidOperationException("Рабочий лист ещё не создан.");
            if (String.IsNullOrEmpty(_sheetNamePrefix))
                throw new InvalidOperationException("Не определён шаблон имени листа.");

            string baseName = SheetNames.BuildValueSheetName(_sheetNamePrefix, lightValue);
            string uniqueName = SheetNames.MakeUnique(GetWorksheetNames(), baseName);
            _dataSheet.Name = uniqueName;
            return uniqueName;
        }

        /// <summary>Saves the workbook in its current location.</summary>
        public void Save()
        {
            if (_workbook == null)
                throw new InvalidOperationException("Книга Excel не открыта.");

            _workbook.Save();
        }

        /// <summary>
        /// Rewrites the data ranges of J-V chart series so the last point
        /// matches the final measurement row.
        /// </summary>
        private void AlignJvChartRanges(int lastRow)
        {
            object chartObjectsObject = _dataSheet.ChartObjects();
            try
            {
                dynamic chartObjects = chartObjectsObject;
                int chartCount = Convert.ToInt32(chartObjects.Count, CultureInfo.InvariantCulture);

                for (int i = 1; i <= chartCount; i++)
                {
                    object chartObjectObject = chartObjects[i];
                    try
                    {
                        dynamic chartObject = chartObjectObject;
                        object chartObjectValue = chartObject.Chart;
                        try
                        {
                            dynamic chart = chartObjectValue;
                            object seriesCollectionObject = chart.SeriesCollection();
                            try
                            {
                                dynamic seriesCollection = seriesCollectionObject;
                                int seriesCount = Convert.ToInt32(seriesCollection.Count, CultureInfo.InvariantCulture);

                                for (int j = 1; j <= seriesCount; j++)
                                {
                                    object seriesObject = seriesCollection[j];
                                    try
                                    {
                                        dynamic series = seriesObject;
                                        string seriesName = Convert.ToString(series.Name, CultureInfo.InvariantCulture);
                                        if (!String.Equals(seriesName, "J-V", StringComparison.OrdinalIgnoreCase))
                                            continue;

                                        string oldFormula = Convert.ToString(series.Formula, CultureInfo.InvariantCulture);
                                        if (String.IsNullOrEmpty(oldFormula))
                                            continue;

                                        string newFormula = JvRangeEndPattern.Replace(
                                            oldFormula,
                                            delegate(Match match)
                                            {
                                                return match.Groups[1].Value + match.Groups[2].Value +
                                                       match.Groups[3].Value +
                                                       lastRow.ToString(CultureInfo.InvariantCulture);
                                            });

                                        if (!String.Equals(newFormula, oldFormula, StringComparison.Ordinal))
                                            series.Formula = newFormula;
                                    }
                                    finally
                                    {
                                        ComObject.Release(seriesObject);
                                    }
                                }
                            }
                            finally
                            {
                                ComObject.Release(seriesCollectionObject);
                            }
                        }
                        finally
                        {
                            ComObject.Release(chartObjectValue);
                        }
                    }
                    finally
                    {
                        ComObject.Release(chartObjectObject);
                    }
                }
            }
            finally
            {
                ComObject.Release(chartObjectsObject);
            }
        }

        /// <summary>Returns the names of all worksheets in workbook order.</summary>
        private List<string> GetWorksheetNames()
        {
            int count = Convert.ToInt32(_worksheets.Count, CultureInfo.InvariantCulture);
            List<string> names = new List<string>(count);

            for (int i = 1; i <= count; i++)
            {
                object sheetObject = _worksheets[i];
                try
                {
                    dynamic sheet = sheetObject;
                    names.Add(Convert.ToString(sheet.Name, CultureInfo.InvariantCulture));
                }
                finally
                {
                    ComObject.Release(sheetObject);
                }
            }

            return names;
        }

        /// <summary>Clears cell contents without removing formatting or charts.</summary>
        private void ClearRange(string address)
        {
            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                range.ClearContents();
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>Writes a scalar value to one cell.</summary>
        private void SetValue(string address, object value)
        {
            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                range.Value2 = value;
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>Writes a two-dimensional block of values to a range.</summary>
        private void SetValues(string address, object[,] values)
        {
            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                range.Value2 = values;
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>Writes a normal Excel formula to one cell.</summary>
        private void SetFormula(string address, string formula)
        {
            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                range.Formula = formula;
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>Writes an array formula to a range.</summary>
        private void SetArrayFormula(string address, string formula)
        {
            object rangeObject = _dataSheet.Range[address];
            try
            {
                dynamic range = rangeObject;
                range.FormulaArray = formula;
            }
            finally
            {
                ComObject.Release(rangeObject);
            }
        }

        /// <summary>
        /// Closes the workbook without saving pending changes, quits the owned
        /// Excel instance, and releases COM references.
        /// </summary>
        public void Dispose()
        {
            if (_disposed)
                return;

            _disposed = true;

            if (_workbookOpen && _workbookObject != null)
            {
                try
                {
                    _workbook.Close(false);
                }
                catch
                {
                    // The workbook may already be closed because Excel failed to start.
                }

                _workbookOpen = false;
            }

            if (_applicationObject != null)
            {
                try
                {
                    _application.Quit();
                }
                catch
                {
                    // Ignore Excel shutdown errors.
                }
            }

            ComObject.Release(_dataSheetObject);
            ComObject.Release(_worksheetsObject);
            ComObject.Release(_workbookObject);
            ComObject.Release(_applicationObject);

            _dataSheetObject = null;
            _dataSheet = null;
            _worksheetsObject = null;
            _worksheets = null;
            _workbookObject = null;
            _workbook = null;
            _applicationObject = null;
            _application = null;

            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}
