// -----------------------------------------------------------------------------
// File: IO/DataFileLocator.cs
// Purpose: Resolves the measurement file, input workbook, and output workbook.
// -----------------------------------------------------------------------------

using System;
using System.Collections.Generic;
using System.IO;

namespace LabTraceWorkbookBuilder
{
    /// <summary>
    /// Paths and processing mode resolved for one application run.
    /// </summary>
    internal sealed class DataSetPaths
    {
        /// <summary>Data directory used for the automatic search, when applicable.</summary>
        public string Folder { get; private set; }

        /// <summary>Absolute path to the LabTrace measurement text file.</summary>
        public string MeasurementsPath { get; private set; }

        /// <summary>Absolute path to the input workbook containing the template.</summary>
        public string WorkbookPath { get; private set; }

        /// <summary>Absolute path to the workbook that will be saved.</summary>
        public string OutputWorkbookPath { get; private set; }

        /// <summary>
        /// True when the input workbook itself is the output workbook.
        /// </summary>
        public bool WritesInPlace
        {
            get
            {
                return String.Equals(WorkbookPath, OutputWorkbookPath, StringComparison.OrdinalIgnoreCase);
            }
        }

        /// <summary>
        /// Creates a resolved set of paths for one processing run.
        /// </summary>
        public DataSetPaths(
            string folder,
            string measurementsPath,
            string workbookPath,
            string outputWorkbookPath)
        {
            Folder = folder;
            MeasurementsPath = measurementsPath;
            WorkbookPath = workbookPath;
            OutputWorkbookPath = outputWorkbookPath;
        }
    }

    /// <summary>
    /// Resolves the working data folder for both Visual Studio runs and standalone builds.
    /// </summary>
    internal static class DataFileLocator
    {
        // Default template workbook name supplied with the assignment.
        private const string PreferredWorkbookName = "1686-1 Кр16 1 склейка ВАХ.xls";

        // How many parent directories are inspected when looking for a Data folder.
        private const int AncestorSearchDepth = 6;

        // Measurement file names preferred over an arbitrary single *.txt file.
        private static readonly string[] PreferredMeasurementsNames =
        {
            "измерения.txt",
            "measurements.txt"
        };

        /// <summary>
        /// Resolves all paths. Explicit file options are used directly; a missing
        /// file is searched in the data folder (or in the directory of the other
        /// file). When no options are supplied, the usual Data-folder search runs.
        /// </summary>
        public static DataSetPaths Locate(CommandLineOptions options)
        {
            if (options == null)
                throw new ArgumentNullException("options");

            string measurementsPath = ResolveExistingFile(options.TextPath, "--text");
            string workbookPath = ResolveExistingFile(options.WorkbookPath, "--book");
            string dataFolder = ResolveDataFolder(options.DataFolder);
            string outputWorkbookPath = ResolveOutputPath(options.OutputPath);

            string baseFolder = dataFolder;
            if (baseFolder == null)
            {
                if (measurementsPath != null)
                    baseFolder = Path.GetDirectoryName(measurementsPath);
                else if (workbookPath != null)
                    baseFolder = Path.GetDirectoryName(workbookPath);
            }

            if (measurementsPath == null && workbookPath == null)
            {
                List<string> folders = BuildSearchFolders(dataFolder);

                for (int i = 0; i < folders.Count; i++)
                {
                    string folder = folders[i];
                    if (!Directory.Exists(folder))
                        continue;

                    string foundMeasurements = FindMeasurements(folder);
                    if (foundMeasurements == null)
                        continue;

                    string foundWorkbook = FindWorkbook(folder);
                    if (foundWorkbook == null)
                        continue;

                    measurementsPath = foundMeasurements;
                    workbookPath = foundWorkbook;
                    baseFolder = folder;
                    break;
                }

                if (measurementsPath == null || workbookPath == null)
                {
                    if (!String.IsNullOrEmpty(dataFolder))
                    {
                        throw new FileNotFoundException(
                            "В папке данных «" + dataFolder + "» не найдены файл измерений и книга Excel. " +
                            "Укажите файлы через --text и --book.");
                    }

                    throw new FileNotFoundException(
                        "Не найдены файл измерений и книга Excel. Ожидается папка Data с файлом «измерения.txt» " +
                        "и единственной книгой .xls, .xlsx или .xlsm. Файлы можно указать через --text и --book.");
                }
            }
            else
            {
                if (measurementsPath == null)
                {
                    measurementsPath = FindInFolderTree(baseFolder, true);
                    if (measurementsPath == null)
                    {
                        throw new FileNotFoundException(
                            "Не найден файл измерений. Укажите его через --text или поместите «измерения.txt» в папку данных.");
                    }
                }

                if (workbookPath == null)
                {
                    workbookPath = FindInFolderTree(baseFolder, false);
                    if (workbookPath == null)
                    {
                        throw new FileNotFoundException(
                            "Не найдена книга Excel. Укажите её через --book или поместите шаблон в папку данных.");
                    }
                }
            }

            if (outputWorkbookPath == null)
                outputWorkbookPath = workbookPath;

            string inputExtension = Path.GetExtension(workbookPath);
            string outputExtension = Path.GetExtension(outputWorkbookPath);
            if (!String.Equals(inputExtension, outputExtension, StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException(
                    "Расширение выходной книги должно совпадать с расширением входной книги (" + inputExtension + ").");
            }

            if (options.DataFolder == null && options.TextPath != null && options.WorkbookPath != null)
                baseFolder = null;

            return new DataSetPaths(baseFolder, measurementsPath, workbookPath, outputWorkbookPath);
        }

        /// <summary>
        /// Looks for a measurement file or workbook directly in the folder and
        /// then in its Data subfolder.
        /// </summary>
        private static string FindInFolderTree(string folder, bool findMeasurements)
        {
            if (String.IsNullOrEmpty(folder))
                return null;

            string found = findMeasurements ? FindMeasurements(folder) : FindWorkbook(folder);
            if (found != null)
                return found;

            string dataSubfolder = Path.Combine(folder, "Data");
            if (!Directory.Exists(dataSubfolder))
                return null;

            return findMeasurements ? FindMeasurements(dataSubfolder) : FindWorkbook(dataSubfolder);
        }

        /// <summary>
        /// Builds the ordered list of folders searched in automatic mode.
        /// </summary>
        private static List<string> BuildSearchFolders(string explicitFolder)
        {
            List<string> folders = new List<string>();

            if (!String.IsNullOrEmpty(explicitFolder))
            {
                AddFolder(folders, explicitFolder);
                AddFolder(folders, Path.Combine(explicitFolder, "Data"));
                return folders;
            }

            string baseDirectory = AppDomain.CurrentDomain.BaseDirectory;
            string currentDirectory = Environment.CurrentDirectory;

            AddFolder(folders, baseDirectory);
            AddFolder(folders, Path.Combine(baseDirectory, "Data"));
            AddAncestorDataFolders(folders, baseDirectory, AncestorSearchDepth);

            AddFolder(folders, currentDirectory);
            AddFolder(folders, Path.Combine(currentDirectory, "Data"));
            AddAncestorDataFolders(folders, currentDirectory, 3);

            return folders;
        }

        /// <summary>
        /// Validates and resolves an explicitly supplied input file.
        /// </summary>
        private static string ResolveExistingFile(string value, string optionName)
        {
            if (String.IsNullOrEmpty(value))
                return null;

            string fullPath = Path.GetFullPath(value);
            if (!File.Exists(fullPath))
                throw new FileNotFoundException("Файл, указанный в " + optionName + ", не найден.", fullPath);

            return fullPath;
        }

        /// <summary>
        /// Validates and resolves a data folder. A file path is accepted as a
        /// compatibility shortcut and converted to its containing directory.
        /// </summary>
        private static string ResolveDataFolder(string value)
        {
            if (String.IsNullOrEmpty(value))
                return null;

            string fullPath = Path.GetFullPath(value);
            if (Directory.Exists(fullPath))
                return fullPath;

            if (File.Exists(fullPath))
                return Path.GetDirectoryName(fullPath);

            throw new DirectoryNotFoundException("Папка данных не найдена: " + fullPath);
        }

        /// <summary>
        /// Resolves the requested output path and rejects a directory path.
        /// </summary>
        private static string ResolveOutputPath(string value)
        {
            if (String.IsNullOrEmpty(value))
                return null;

            string fullPath = Path.GetFullPath(value);
            if (Directory.Exists(fullPath))
                throw new InvalidOperationException("Параметр --output должен указывать файл, а не папку.");

            return fullPath;
        }

        /// <summary>
        /// Adds Data folders found above the specified start directory.
        /// </summary>
        private static void AddAncestorDataFolders(List<string> folders, string startDirectory, int depth)
        {
            if (String.IsNullOrEmpty(startDirectory))
                return;

            DirectoryInfo directory = new DirectoryInfo(startDirectory);
            for (int i = 0; i < depth && directory.Parent != null; i++)
            {
                directory = directory.Parent;
                AddFolder(folders, Path.Combine(directory.FullName, "Data"));
            }
        }

        /// <summary>
        /// Adds a folder to the search list once, using case-insensitive
        /// comparison so the same directory is not checked twice on Windows.
        /// </summary>
        private static void AddFolder(List<string> folders, string folder)
        {
            if (String.IsNullOrEmpty(folder))
                return;

            string fullPath = Path.GetFullPath(folder);
            for (int i = 0; i < folders.Count; i++)
            {
                if (String.Equals(folders[i], fullPath, StringComparison.OrdinalIgnoreCase))
                    return;
            }

            folders.Add(fullPath);
        }

        /// <summary>
        /// Finds the preferred measurement file or a single available *.txt file.
        /// </summary>
        private static string FindMeasurements(string folder)
        {
            for (int i = 0; i < PreferredMeasurementsNames.Length; i++)
            {
                string preferred = Path.Combine(folder, PreferredMeasurementsNames[i]);
                if (File.Exists(preferred))
                    return preferred;
            }

            string[] files = Directory.GetFiles(folder, "*.txt");
            List<string> candidates = new List<string>();
            for (int i = 0; i < files.Length; i++)
            {
                string name = Path.GetFileName(files[i]);
                if (name.StartsWith("~$", StringComparison.OrdinalIgnoreCase))
                    continue;
                candidates.Add(files[i]);
            }

            if (candidates.Count == 1)
                return candidates[0];

            if (candidates.Count > 1)
            {
                throw new InvalidOperationException(
                    "В папке " + folder + " найдено несколько текстовых файлов с данными. " +
                    "Оставьте один файл или назовите нужный файл «измерения.txt».");
            }

            return null;
        }

        /// <summary>
        /// Finds the preferred workbook or a single available Excel workbook,
        /// ignoring temporary and backup files.
        /// </summary>
        private static string FindWorkbook(string folder)
        {
            string preferred = Path.Combine(folder, PreferredWorkbookName);
            if (File.Exists(preferred))
                return preferred;

            string[] files = Directory.GetFiles(folder);
            List<string> candidates = new List<string>();

            for (int i = 0; i < files.Length; i++)
            {
                string extension = Path.GetExtension(files[i]).ToLowerInvariant();
                if (extension != ".xls" && extension != ".xlsx" && extension != ".xlsm")
                    continue;

                string name = Path.GetFileName(files[i]);
                if (name.StartsWith("~$", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (name.IndexOf("_backup_", StringComparison.OrdinalIgnoreCase) >= 0)
                    continue;

                candidates.Add(files[i]);
            }

            if (candidates.Count == 1)
                return candidates[0];

            if (candidates.Count > 1)
            {
                throw new InvalidOperationException(
                    "В папке " + folder + " найдено несколько книг Excel. " +
                    "Оставьте одну книгу или верните исходное имя шаблона.");
            }

            return null;
        }
    }
}
