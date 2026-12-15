// -----------------------------------------------------------------------------
// File: Utilities/CommandLineOptions.cs
// Purpose: Parses command-line switches and provides the Russian help text.
// -----------------------------------------------------------------------------

using System;
using System.Text;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Strongly typed view of the command-line arguments accepted by the
    /// application. Missing numeric options remain null so the caller can
    /// fall back to the template or to an interactive prompt.
    /// </summary>
    internal sealed class CommandLineOptions
    {
        private string _dataFolder;
        private string _textPath;
        private string _workbookPath;
        private string _outputPath;
        private double? _area;
        private double? _jeqe;
        private bool? _autoScaleCharts;

        /// <summary>True when the user requested help instead of a processing run.</summary>
        public bool ShowHelp { get; private set; }

        /// <summary>Data directory supplied by --data or by the positional argument.</summary>
        public string DataFolder { get { return _dataFolder; } }

        /// <summary>Measurement file supplied by --text.</summary>
        public string TextPath { get { return _textPath; } }

        /// <summary>Input workbook supplied by --book.</summary>
        public string WorkbookPath { get { return _workbookPath; } }

        /// <summary>Output workbook supplied by --output.</summary>
        public string OutputPath { get { return _outputPath; } }

        /// <summary>Area supplied by --area, or null when it must be resolved later.</summary>
        public double? Area { get { return _area; } }

        /// <summary>JEQE supplied by --jeqe, or null when it must be resolved later.</summary>
        public double? Jeqe { get { return _jeqe; } }

        /// <summary>
        /// True when --auto-scale-charts was supplied. Null means the program
        /// should inspect the template and ask the user when axes are fixed.
        /// </summary>
        public bool? AutoScaleCharts { get { return _autoScaleCharts; } }

        private CommandLineOptions()
        {
        }

        /// <summary>
        /// Parses the raw argument array. Help aliases are detected before the
        /// normal option loop so --help always succeeds.
        /// </summary>
        public static CommandLineOptions Parse(string[] args)
        {
            CommandLineOptions options = new CommandLineOptions();
            if (args == null)
                return options;

            for (int i = 0; i < args.Length; i++)
            {
                if (IsHelpArgument(args[i]))
                {
                    options.ShowHelp = true;
                    return options;
                }
            }

            string positionalFolder = null;

            for (int i = 0; i < args.Length; i++)
            {
                string argument = args[i];
                if (argument == null || argument.Length == 0)
                    continue;

                if (argument.StartsWith("--", StringComparison.Ordinal))
                {
                    string name;
                    string inlineValue;
                    SplitLongOption(argument, out name, out inlineValue);

                    if (String.Equals(name, "--data", StringComparison.OrdinalIgnoreCase))
                    {
                        AssignOnce(ref options._dataFolder, GetValue(args, ref i, name, inlineValue), name);
                    }
                    else if (String.Equals(name, "--text", StringComparison.OrdinalIgnoreCase))
                    {
                        AssignOnce(ref options._textPath, GetValue(args, ref i, name, inlineValue), name);
                    }
                    else if (String.Equals(name, "--book", StringComparison.OrdinalIgnoreCase))
                    {
                        AssignOnce(ref options._workbookPath, GetValue(args, ref i, name, inlineValue), name);
                    }
                    else if (String.Equals(name, "--output", StringComparison.OrdinalIgnoreCase))
                    {
                        AssignOnce(ref options._outputPath, GetValue(args, ref i, name, inlineValue), name);
                    }
                    else if (String.Equals(name, "--area", StringComparison.OrdinalIgnoreCase))
                    {
                        double value = ParsePositiveNumber(GetValue(args, ref i, name, inlineValue), name);
                        AssignOnce(ref options._area, value, name);
                    }
                    else if (String.Equals(name, "--jeqe", StringComparison.OrdinalIgnoreCase))
                    {
                        double value = ParsePositiveNumber(GetValue(args, ref i, name, inlineValue), name);
                        AssignOnce(ref options._jeqe, value, name);
                    }
                    else if (String.Equals(name, "--auto-scale-charts", StringComparison.OrdinalIgnoreCase))
                    {
                        if (inlineValue != null)
                            throw new ArgumentException("Параметр " + name + " не принимает значение.");
                        if (options._autoScaleCharts.HasValue)
                            throw new ArgumentException("Параметр " + name + " указан несколько раз.");
                        options._autoScaleCharts = true;
                    }
                    else
                    {
                        throw new ArgumentException("Неизвестный параметр: " + name + ".");
                    }
                }
                else if (argument.StartsWith("-", StringComparison.Ordinal) ||
                         argument.StartsWith("/", StringComparison.Ordinal))
                {
                    throw new ArgumentException("Неизвестный параметр: " + argument + ".");
                }
                else
                {
                    if (positionalFolder != null)
                        throw new ArgumentException("Можно указать только одну папку данных позиционным аргументом.");
                    positionalFolder = argument;
                }
            }

            if (positionalFolder != null)
            {
                if (options._dataFolder != null)
                {
                    throw new ArgumentException(
                        "Папка данных указана дважды: через --data и позиционным аргументом.");
                }

                options._dataFolder = positionalFolder;
            }

            return options;
        }

        /// <summary>
        /// Returns the complete help text shown by --help, -h, and /?.
        /// </summary>
        public static string GetHelpText()
        {
            StringBuilder text = new StringBuilder();
            text.AppendLine("LabTraceWorkbookBuilder — автоматическая обработка измерений LabTrace и заполнение книги Excel.");
            text.AppendLine();
            text.AppendLine("Использование:");
            text.AppendLine("  LabTraceWorkbookBuilder.exe [параметры]");
            text.AppendLine("  LabTraceWorkbookBuilder.exe [папка-с-данными]");
            text.AppendLine();
            text.AppendLine("Параметры:");
            text.AppendLine("  --data <папка>     Папка с исходными файлами. Если не указана, программа");
            text.AppendLine("                     ищет Data рядом с исполняемым файлом, в его родительских");
            text.AppendLine("                     и текущем каталогах.");
            text.AppendLine("  --text <файл>      Файл измерений LabTrace. Если не указан, ищется");
            text.AppendLine("                     измерения.txt (или measurements.txt / единственный *.txt).");
            text.AppendLine("  --book <файл>      Входная книга Excel с шаблоном. Если не указана, ищется");
            text.AppendLine("                     1686-1 Кр16 1 склейка ВАХ.xls (или единственный .xls/.xlsx/.xlsm).");
            text.AppendLine("  --output <файл>    Выходная книга. Если не указана, входная книга сохраняется");
            text.AppendLine("                     на месте с резервной копией. Расширение должно совпадать");
            text.AppendLine("                     с расширением входной книги.");
            text.AppendLine("  --area <число>     Площадь светового элемента в см². Если параметр не задан,");
            text.AppendLine("                     проверяется H1 в шаблоне; найденное значение предлагается,");
            text.AppendLine("                     иначе программа запрашивает ввод.");
            text.AppendLine("  --jeqe <число>     Значение JEQE в A/cm². Если параметр не задан, проверяется");
            text.AppendLine("                     H4 в шаблоне; найденное значение предлагается, иначе");
            text.AppendLine("                     программа запрашивает ввод.");
            text.AppendLine("  --auto-scale-charts");
            text.AppendLine("                     Автоматически пересчитать масштаб графиков J-V");
            text.AppendLine("                     с фиксированной осью Y. Если параметр не задан, программа");
            text.AppendLine("                     спросит об этом, когда в шаблоне есть такие графики.");
            text.AppendLine("                     При запросе: Enter — да, n — нет.");
            text.AppendLine("  --help, -h, /?     Показать эту справку и выйти.");
            text.AppendLine();
            text.AppendLine("Параметры можно записывать как --параметр значение или --параметр=значение.");
            text.AppendLine();
            text.AppendLine("Если --output указывает на другой файл, исходная книга не изменяется.");
            text.AppendLine("Существующий выходной файл перезаписывается; перед этим создаётся резервная копия.");
            text.AppendLine("При запуске программа выводит принятые параметры, итоговые пути и имя листа-шаблона.");
            text.AppendLine("Шаблоном считается последний лист, имя которого содержит C=число;");
            text.AppendLine("допускаются произвольный префикс, кириллица/китайские символы и суффикс (2).");
            text.AppendLine("Если --area или --jeqe не заданы, программа проверяет H1/H4 в шаблоне и");
            text.AppendLine("предлагает найденные значения (Enter — принять) либо запрашивает ввод.");
            text.AppendLine();
            text.AppendLine("Примеры:");
            text.AppendLine("  LabTraceWorkbookBuilder.exe");
            text.AppendLine("  LabTraceWorkbookBuilder.exe \"D:\\Data\"");
            text.AppendLine("  LabTraceWorkbookBuilder.exe --data \"D:\\Data\"");
            text.AppendLine("  LabTraceWorkbookBuilder.exe --text \"D:\\Data\\измерения.txt\" --book \"D:\\Data\\template.xls\"");
            text.AppendLine("  LabTraceWorkbookBuilder.exe --text \"D:\\Data\\измерения.txt\" --book \"D:\\Data\\template.xls\" --output \"D:\\Out\\result.xls\"");
            text.AppendLine("  LabTraceWorkbookBuilder.exe --data \"D:\\Data\" --output \"D:\\Out\\result.xls\"");
            text.AppendLine("  LabTraceWorkbookBuilder.exe --data \"D:\\Data\" --area 2.341 --jeqe 0.038 --output \"D:\\Out\\result.xls\"");
            text.AppendLine("  LabTraceWorkbookBuilder.exe --data \"D:\\Data\" --area 2.341 --jeqe 0.038 --auto-scale-charts --output \"D:\\Out\\result.xls\"");
            return text.ToString();
        }

        /// <summary>Checks whether an argument is one of the supported help aliases.</summary>
        private static bool IsHelpArgument(string argument)
        {
            return String.Equals(argument, "--help", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(argument, "-h", StringComparison.OrdinalIgnoreCase) ||
                   String.Equals(argument, "/?", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>Splits --option=value into the option name and inline value.</summary>
        private static void SplitLongOption(string argument, out string name, out string inlineValue)
        {
            int equalsIndex = argument.IndexOf('=');
            if (equalsIndex < 0)
            {
                name = argument;
                inlineValue = null;
            }
            else
            {
                name = argument.Substring(0, equalsIndex);
                inlineValue = argument.Substring(equalsIndex + 1);
            }
        }

        /// <summary>
        /// Reads the next argument as the value of an option and rejects a
        /// missing value or another option in that position.
        /// </summary>
        private static string GetValue(string[] args, ref int index, string optionName, string inlineValue)
        {
            if (inlineValue != null)
            {
                if (inlineValue.Length == 0)
                    throw new ArgumentException("Для параметра " + optionName + " не указано значение.");
                return inlineValue;
            }

            if (index + 1 >= args.Length)
                throw new ArgumentException("Для параметра " + optionName + " не указано значение.");

            string next = args[index + 1];
            if (next == null || next.Length == 0 || next.StartsWith("--", StringComparison.Ordinal))
                throw new ArgumentException("Для параметра " + optionName + " не указано значение.");

            index++;
            return next;
        }

        /// <summary>
        /// Assigns a string option exactly once; repeated options are rejected.
        /// </summary>
        private static void AssignOnce(ref string target, string value, string optionName)
        {
            if (target != null)
                throw new ArgumentException("Параметр " + optionName + " указан несколько раз.");
            target = value;
        }

        /// <summary>
        /// Assigns a numeric option exactly once; repeated options are rejected.
        /// </summary>
        private static void AssignOnce(ref double? target, double value, string optionName)
        {
            if (target.HasValue)
                throw new ArgumentException("Параметр " + optionName + " указан несколько раз.");
            target = value;
        }

        /// <summary>
        /// Validates that an option value is a positive finite number.
        /// </summary>
        private static double ParsePositiveNumber(string text, string optionName)
        {
            double value;
            if (!NumberParser.TryParse(text, out value) || !(value > 0.0) || !NumberParser.IsFinite(value))
            {
                throw new ArgumentException(
                    "Для параметра " + optionName + " требуется положительное число.");
            }

            return value;
        }
    }
}
