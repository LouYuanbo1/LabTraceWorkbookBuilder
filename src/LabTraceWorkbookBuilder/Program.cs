// -----------------------------------------------------------------------------
// Build (target: .NET Framework 4.0):
//   PowerShell (run from the project root, the folder containing
//   LabTraceWorkbookBuilder.sln):
//     & "C:\Windows\Microsoft.NET\Framework\v4.0.30319\MSBuild.exe" LabTraceWorkbookBuilder.sln /t:Rebuild /p:Configuration=Debug /tv:4.0 /v:minimal /nologo
//   The project file keeps ToolsVersion="15.0"; pass /tv:4.0 to select the
//   .NET Framework 4.0 toolset explicitly. Output:
//   src\LabTraceWorkbookBuilder\bin\Debug\LabTraceWorkbookBuilder.exe
// -----------------------------------------------------------------------------
// -----------------------------------------------------------------------------
// LabTraceWorkbookBuilder - Program.cs
// -----------------------------------------------------------------------------
// Entry point and workflow orchestration for the LabTrace-to-Excel processing
// tool. This file resolves the input files, reads measurement rows, resolves
// the area and JEQE values, fills the Excel template, recalculates H5:H11,
// names the new worksheet, and saves the workbook.
//
// Command-line parameters:
//   --data <folder>     Data folder. When omitted, Data is searched near the
//                       executable, in its parent folders, and in the current
//                       directory.
//   --text <file>       LabTrace measurement text file. When omitted, the
//                       program selects измерения.txt, measurements.txt, or the
//                       only *.txt file in the data folder.
//   --book <file>       Input Excel workbook containing the template. When
//                       omitted, the program selects the expected workbook or
//                       the only .xls/.xlsx/.xlsm file in the data folder.
//   --output <file>     Output workbook. When omitted, the input workbook is
//                       modified in place. A different output path leaves the
//                       input workbook unchanged; an existing output file is
//                       backed up before being overwritten. The extension must
//                       match the input workbook.
//   --area <number>     Solar cell area in cm^2. When omitted, H1 of the
//                       template C= worksheet is offered as the default. Enter
//                       accepts it; any other input must be a positive number.
//                       If H1 is empty or invalid, the value is required.
//   --jeqe <number>     JEQE value in A/cm^2. When omitted, H4 of the template
//                       C= worksheet is offered in the same way.
//   --auto-scale-charts Recalculate the local Y range of every J-V chart whose
//                       Y axis is fully fixed, and auto-scale those charts' X
//                       axes. When omitted, the program asks about this only if
//                       such charts exist in the template.
//   --help, -h, /?      Prints the complete option list and exits without
//                       waiting for Enter.
//   <folder>            Positional shorthand for --data.
//
// Every option also accepts the --option=value form. Command-line values have
// priority over template suggestions. If only one numeric option is missing,
// only that value is requested. A normal run waits for Enter at the end so a
// console window started from a shortcut does not close immediately.
// New result worksheets are appended after all existing worksheets and carry
// an internal marker so later runs never mistake them for the template.
// The template is the last worksheet whose name contains C=<number>; arbitrary
// prefixes and duplicate suffixes such as " (2)" are accepted.
//
// Usage examples:
//   LabTraceWorkbookBuilder.exe
//   LabTraceWorkbookBuilder.exe "D:\Data"
//   LabTraceWorkbookBuilder.exe --data "D:\Data"
//   LabTraceWorkbookBuilder.exe --text "D:\Data\измерения.txt" --book "D:\Data\template.xls"
//   LabTraceWorkbookBuilder.exe --text "D:\Data\измерения.txt" --book "D:\Data\template.xls" --output "D:\Out\result.xls"
//   LabTraceWorkbookBuilder.exe --data "D:\Data" --area 2.341 --jeqe 0.038 --output "D:\Out\result.xls"
//   LabTraceWorkbookBuilder.exe --data "D:\Data" --area 2.341 --jeqe 0.038 --auto-scale-charts --output "D:\Out\result.xls"
//   LabTraceWorkbookBuilder.exe --help
//
// Target runtime: .NET Framework 4.0 (C# 4-compatible syntax).
// -----------------------------------------------------------------------------

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Console composition root. It wires together file discovery, measurement
    /// parsing, input resolution, formula planning, and Excel automation.
    /// </summary>
    internal static class Program
    {
        /// <summary>
        /// Entry point. Parses arguments, handles help and parameter errors,
        /// executes the processing workflow, and returns a process exit code.
        /// </summary>
        private static int Main(string[] args)
        {
            try
            {
                Console.OutputEncoding = Encoding.UTF8;
            }
            catch
            {
                // The console can refuse a code page under some launchers; the numbers are still valid.
            }

            CommandLineOptions options;
            try
            {
                options = CommandLineOptions.Parse(args);
            }
            catch (Exception exception)
            {
                Console.WriteLine();
                Console.WriteLine("Ошибка параметров командной строки: " + exception.Message);
                Console.WriteLine("Используйте --help для просмотра списка параметров.");
                WaitForExit();
                Environment.ExitCode = 1;
                return 1;
            }

            if (options.ShowHelp)
            {
                Console.Write(CommandLineOptions.GetHelpText());
                return 0;
            }

            bool success = false;
            try
            {
                Run(options);
                success = true;
            }
            catch (Exception exception)
            {
                Console.WriteLine();
                Console.WriteLine("Ошибка: " + exception.Message);
                Console.WriteLine(
                    "Проверьте параметры, исходные файлы, что книга Excel закрыта, " +
                    "файл доступен для записи и установлен Microsoft Excel.");
            }
            finally
            {
                WaitForExit();
            }

            if (!success)
                Environment.ExitCode = 1;

            return success ? 0 : 1;
        }

        /// <summary>
        /// Processes one measurement set from start to finish.
        /// </summary>
        private static void Run(CommandLineOptions options)
        {
            Console.WriteLine("LabTraceWorkbookBuilder: автоматическая обработка измерений");
            Console.WriteLine("--------------------------------------------------");

            // Resolve the effective files and print both raw and resolved values.
            DataSetPaths paths = DataFileLocator.Locate(options);
            PrintParameters(options, paths);

            // Read the measurement rows before asking for numeric inputs.
            List<MeasurementPoint> points = MeasurementFileReader.Load(paths.MeasurementsPath);
            Console.WriteLine("Измерений: " + points.Count.ToString(CultureInfo.InvariantCulture));

            double? templateArea = null;
            double? templateJeqe = null;
            bool templateHasFixedJvCharts = false;

            bool needTemplateValues = !options.Area.HasValue || !options.Jeqe.HasValue;
            bool needChartInfo = !options.AutoScaleCharts.HasValue;

            // Inspect the template only when a value or the chart decision needs it.
            if (needTemplateValues || needChartInfo)
            {
                Console.WriteLine("Проверка параметров в шаблоне...");
                using (ExcelWorkbookEditor template = new ExcelWorkbookEditor(paths.WorkbookPath, true))
                {
                    if (needTemplateValues)
                        template.ReadTemplateInputs(out templateArea, out templateJeqe);
                    if (needChartInfo)
                        templateHasFixedJvCharts = template.TemplateHasFixedJvCharts();
                }
            }

            // Command-line values win; otherwise use a confirmed template value
            // or ask for the missing value.
            double area = ResolveArea(options.Area, templateArea);
            double jeqe = ResolveJeqe(options.Jeqe, templateJeqe);

            bool autoScaleCharts;
            if (options.AutoScaleCharts.HasValue)
            {
                autoScaleCharts = options.AutoScaleCharts.Value;
            }
            else if (templateHasFixedJvCharts)
            {
                autoScaleCharts = ConsoleDialog.ReadConfirmationWithDefault(
                    "Автоматически пересчитать масштаб графиков J-V " +
                    "с фиксированной осью Y? " +
                    "[Enter — да, n — нет]: ",
                    true,
                    "Введите Enter для «да» или n для «нет»: ");
            }
            else
            {
                autoScaleCharts = false;
            }

            Console.WriteLine("Площадь: " + area.ToString("0.######", CultureInfo.InvariantCulture) + " см^2");
            Console.WriteLine("JEQE: " + jeqe.ToString("0.######", CultureInfo.InvariantCulture) + " A/cm^2");
            Console.WriteLine(
                "Автоматическое масштабирование графиков J-V: " +
                (autoScaleCharts
                    ? "да"
                    : (!options.AutoScaleCharts.HasValue && !templateHasFixedJvCharts
                        ? "не требуется"
                        : "нет")));

            // Prepare the workbook that will actually be modified.
            string targetWorkbookPath = paths.OutputWorkbookPath;
            string backupPath;
            if (paths.WritesInPlace)
                backupPath = TryCreateBackup(targetWorkbookPath);
            else
                backupPath = PrepareOutputWorkbook(paths.WorkbookPath, targetWorkbookPath);

            if (backupPath != null)
                Console.WriteLine("Резервная копия: " + Path.GetFileName(backupPath));

            // Open the target workbook and rebuild the measurement sheet.
            using (ExcelWorkbookEditor excel = new ExcelWorkbookEditor(targetWorkbookPath))
            {
                excel.PrepareMeasurementSheet(points, area, jeqe);
                Console.WriteLine("Лист шаблона: " + excel.TemplateSheetName);

                int lastRow = ExcelWorkbookEditor.DataStartRow + points.Count - 1;
                List<double?> voltage = excel.ReadColumn("D", ExcelWorkbookEditor.DataStartRow, lastRow);
                List<double?> currentDensity = excel.ReadColumn("E", ExcelWorkbookEditor.DataStartRow, lastRow);

                // H5 and H6 are independent of each other and are written first.
                SummaryPlan h5 = SummaryFormulaBuilder.Create(
                    SummaryLayout.H5, voltage, currentDensity, ExcelWorkbookEditor.DataStartRow);
                SummaryPlan h6 = SummaryFormulaBuilder.Create(
                    SummaryLayout.H6, currentDensity, voltage, ExcelWorkbookEditor.DataStartRow);

                excel.WriteFormula(SummaryLayout.H5.CellRow, h5.Formula);
                excel.WriteFormula(SummaryLayout.H6.CellRow, h6.Formula);
                excel.Recalculate();
                PrintPlan(h5);
                PrintPlan(h6);

                if (!h5.HasCrossing)
                {
                    throw new InvalidOperationException(
                        "Не найдено пересечение нуля в столбце D (напряжение). Расчёт C невозможен.");
                }

                // These formulas rely on the recalculated H5/H6 columns.
                List<double?> darkVoltage = excel.ReadColumn("T", ExcelWorkbookEditor.DataStartRow, lastRow);
                List<double?> darkProfile = excel.ReadColumn("W", ExcelWorkbookEditor.DataStartRow, lastRow);
                List<double?> shiftedDark = excel.ReadColumn("N", ExcelWorkbookEditor.DataStartRow, lastRow);
                List<double?> darkCurrent = excel.ReadColumn("M", ExcelWorkbookEditor.DataStartRow, lastRow);
                List<double?> combined = excel.ReadColumn("X", ExcelWorkbookEditor.DataStartRow, lastRow);

                SummaryPlan h7 = SummaryFormulaBuilder.Create(
                    SummaryLayout.H7, darkProfile, darkVoltage, ExcelWorkbookEditor.DataStartRow);
                SummaryPlan h8 = SummaryFormulaBuilder.Create(
                    SummaryLayout.H8, shiftedDark, darkCurrent, ExcelWorkbookEditor.DataStartRow);
                SummaryPlan h10 = SummaryFormulaBuilder.Create(
                    SummaryLayout.H10, combined, darkProfile, ExcelWorkbookEditor.DataStartRow);
                SummaryPlan h11 = SummaryFormulaBuilder.Create(
                    SummaryLayout.H11, combined, darkVoltage, ExcelWorkbookEditor.DataStartRow);

                excel.WriteFormula(SummaryLayout.H7.CellRow, h7.Formula);
                excel.WriteFormula(SummaryLayout.H8.CellRow, h8.Formula);
                excel.Recalculate();

                // Q depends on H8, so H9 is evaluated after an extra recalculation.
                List<double?> darkSource = excel.ReadColumn("K", ExcelWorkbookEditor.DataStartRow, lastRow);
                List<double?> sintonShifted = excel.ReadColumn("Q", ExcelWorkbookEditor.DataStartRow, lastRow);

                SummaryPlan h9 = SummaryFormulaBuilder.Create(
                    SummaryLayout.H9, sintonShifted, darkSource, ExcelWorkbookEditor.DataStartRow);
                excel.WriteFormula(SummaryLayout.H9.CellRow, h9.Formula);
                excel.WriteFormula(SummaryLayout.H10.CellRow, h10.Formula);
                excel.WriteFormula(SummaryLayout.H11.CellRow, h11.Formula);
                excel.Recalculate();

                PrintPlan(h7);
                PrintPlan(h8);
                PrintPlan(h9);
                PrintPlan(h10);
                PrintPlan(h11);

                if (autoScaleCharts)
                {
                    double h5Value;
                    if (!excel.TryReadNumber("H5", out h5Value))
                    {
                        throw new InvalidOperationException(
                            "Ячейка H5 не рассчиталась в число; масштабирование графиков J-V невозможно.");
                    }

                    excel.RescaleJvCharts(h5Value);
                }

                // H14 is the final C value used for the result worksheet name.
                double lightValue;
                if (!excel.TryReadNumber("H14", out lightValue))
                {
                    throw new InvalidOperationException(
                        "Ячейка H14 не рассчиталась в число (содержимое: «" +
                        excel.ReadDisplayText("H14") + "»). Проверьте исходные данные и формулы шаблона.");
                }

                string finalName = excel.NameDataSheet(lightValue);
                excel.Save();

                Console.WriteLine();
                Console.WriteLine("Готово.");
                Console.WriteLine("Создан лист: " + finalName);
                Console.WriteLine("H14 (C): " + lightValue.ToString("0.000000", CultureInfo.InvariantCulture));
                Console.WriteLine("Обработано измерений: " + points.Count.ToString(CultureInfo.InvariantCulture));
                Console.WriteLine("Книга сохранена: " + targetWorkbookPath);
                if (!paths.WritesInPlace)
                    Console.WriteLine("Входная книга не изменялась: " + paths.WorkbookPath);
                if (backupPath != null)
                    Console.WriteLine("Резервная копия: " + backupPath);
            }
        }

        /// <summary>
        /// Prints the generated formula for one summary cell and notes when a
        /// zero crossing was not found.
        /// </summary>
        private static void PrintPlan(SummaryPlan plan)
        {
            string message = "H" + plan.Rule.CellRow.ToString(CultureInfo.InvariantCulture) + ": " + plan.Formula;
            if (!plan.HasCrossing)
            {
                message += " (пересечение нуля в столбце " + plan.Rule.ZeroColumn + " не найдено)";
            }
            Console.WriteLine(message);
        }

        /// <summary>
        /// Prints the raw command-line options and the paths resolved for this run.
        /// </summary>
        private static void PrintParameters(CommandLineOptions options, DataSetPaths paths)
        {
            Console.WriteLine("Параметры командной строки:");
            Console.WriteLine("  --data   : " + FormatOption(options.DataFolder));
            Console.WriteLine("  --text   : " + FormatOption(options.TextPath));
            Console.WriteLine("  --book   : " + FormatOption(options.WorkbookPath));
            Console.WriteLine("  --output : " + FormatOption(options.OutputPath));
            Console.WriteLine("  --area   : " + FormatNumberOption(options.Area));
            Console.WriteLine("  --jeqe   : " + FormatNumberOption(options.Jeqe));
            Console.WriteLine("  --auto-scale-charts : " + (options.AutoScaleCharts.HasValue ? "да" : "не задано"));
            Console.WriteLine("Используются:");

            if (!String.IsNullOrEmpty(paths.Folder))
                Console.WriteLine("  Папка данных: " + paths.Folder);

            Console.WriteLine("  Файл измерений: " + paths.MeasurementsPath);
            Console.WriteLine("  Книга-шаблон: " + paths.WorkbookPath);

            if (paths.WritesInPlace)
                Console.WriteLine("  Выходная книга: " + paths.OutputWorkbookPath + " (изменяется на месте)");
            else
                Console.WriteLine("  Выходная книга: " + paths.OutputWorkbookPath);
        }

        /// <summary>Displays a string option or a placeholder for a missing value.</summary>
        private static string FormatOption(string value)
        {
            return String.IsNullOrEmpty(value) ? "не задано" : value;
        }

        /// <summary>Displays a numeric option or a placeholder for a missing value.</summary>
        private static string FormatNumberOption(double? value)
        {
            return value.HasValue
                ? value.Value.ToString("G", CultureInfo.InvariantCulture)
                : "не задано";
        }

        /// <summary>
        /// Resolves the cell area from the command line, a confirmed template
        /// value in H1, or a required console prompt.
        /// </summary>
        private static double ResolveArea(double? provided, double? templateValue)
        {
            if (provided.HasValue)
                return provided.Value;

            if (templateValue.HasValue && templateValue.Value > 0.0 && NumberParser.IsFinite(templateValue.Value))
            {
                string defaultValue = FormatInputValue(templateValue.Value);
                return ConsoleDialog.ReadPositiveNumberWithDefault(
                    "В шаблоне указана площадь " + defaultValue + " см^2. " +
                    "Использовать её? [Enter — да, иначе введите новое значение]: ",
                    templateValue.Value,
                    "Введите положительное число или нажмите Enter, чтобы использовать " + defaultValue + ": ");
            }

            return ConsoleDialog.ReadPositiveNumber(
                "Площадь светового элемента, см^2: ",
                "Введите положительное число, например 2.341: ");
        }

        /// <summary>
        /// Resolves JEQE from the command line, a confirmed template value in H4,
        /// or a required console prompt.
        /// </summary>
        private static double ResolveJeqe(double? provided, double? templateValue)
        {
            if (provided.HasValue)
                return provided.Value;

            if (templateValue.HasValue && templateValue.Value > 0.0 && NumberParser.IsFinite(templateValue.Value))
            {
                string defaultValue = FormatInputValue(templateValue.Value);
                return ConsoleDialog.ReadPositiveNumberWithDefault(
                    "В шаблоне указано значение JEQE " + defaultValue + " A/cm^2. " +
                    "Использовать его? [Enter — да, иначе введите новое значение]: ",
                    templateValue.Value,
                    "Введите положительное число или нажмите Enter, чтобы использовать " + defaultValue + ": ");
            }

            return ConsoleDialog.ReadPositiveNumber(
                "JEQE, A/cm^2: ",
                "Введите положительное число, например 0.038: ");
        }

        /// <summary>Formats a numeric default shown in interactive prompts.</summary>
        private static string FormatInputValue(double value)
        {
            return value.ToString("0.########", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Creates the output directory when necessary, backs up an existing
        /// output file, and copies the input workbook to the output path.
        /// </summary>
        private static string PrepareOutputWorkbook(string inputWorkbookPath, string outputWorkbookPath)
        {
            string outputDirectory = Path.GetDirectoryName(outputWorkbookPath);
            if (!String.IsNullOrEmpty(outputDirectory) && !Directory.Exists(outputDirectory))
            {
                Directory.CreateDirectory(outputDirectory);
                Console.WriteLine("Создана папка: " + outputDirectory);
            }

            string backupPath = null;
            if (File.Exists(outputWorkbookPath))
                backupPath = TryCreateBackup(outputWorkbookPath);

            File.Copy(inputWorkbookPath, outputWorkbookPath, true);
            Console.WriteLine("Создана выходная книга: " + outputWorkbookPath);
            Console.WriteLine("Входная книга не изменяется.");
            return backupPath;
        }

        /// <summary>Prints a final message and waits for the Enter key.</summary>
        private static void WaitForExit()
        {
            Console.WriteLine();
            Console.WriteLine("Нажмите Enter для выхода.");
            Console.ReadLine();
        }

        /// <summary>
        /// Creates a timestamped backup next to the workbook. Returns the backup
        /// path, or null when the copy could not be created.
        /// </summary>
        private static string TryCreateBackup(string workbookPath)
        {
            try
            {
                string directory = Path.GetDirectoryName(workbookPath);
                string stem = Path.GetFileNameWithoutExtension(workbookPath);
                string extension = Path.GetExtension(workbookPath);
                string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture);
                string candidate = Path.Combine(directory, stem + "_backup_" + stamp + extension);

                int suffix = 2;
                while (File.Exists(candidate))
                {
                    candidate = Path.Combine(
                        directory,
                        stem + "_backup_" + stamp + "_" +
                        suffix.ToString(CultureInfo.InvariantCulture) + extension);
                    suffix++;
                }

                File.Copy(workbookPath, candidate, false);
                return candidate;
            }
            catch (Exception exception)
            {
                Console.WriteLine("Предупреждение: резервная копия не создана (" + exception.Message + ").");
                return null;
            }
        }
    }
}
