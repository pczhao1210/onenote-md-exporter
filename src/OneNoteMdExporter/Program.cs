using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using alxnbl.OneNoteMdExporter.Services;
using alxnbl.OneNoteMdExporter.Services.Export;
using CommandLine;
using Serilog;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;

namespace alxnbl.OneNoteMdExporter
{
    public class Program
    {
        private const string loggerFilename = "logs.txt";

        public class Options
        {
            [Option('n', "notebook", Required = false, HelpText = "The name of the notebook to export")]
            public string NotebookName { get; set; }

            [Option('f', "format", Required = false, HelpText = "1: Obsidian Markdown; 2: Joplin RAW; 3: portable Markdown")]
            public string ExportFormat { get; set; }

            [Option('s', "section", Required = false, HelpText = "The name of the section to export, apply only if notebook parameter used")]
            public string SectionName { get; set; }

            [Option('p', "page", Required = false, HelpText = "The name of the section page to export, apply only if section parameter used")]
            public string PageName { get; set; }

            [Option("no-input", Required = false, HelpText = "Do not request user input")]
            public bool NoInput { get; set; }

            [Option("all-notebooks", Required = false, HelpText = "Exports all notebooks, if specified with --notebook, notebook name is ignored")]
            public bool AllNotebooks { get; set; }

            [Option("debug", Required = false, HelpText = "Debug mode")]
            public bool Debug { get; set; }

            [Option("resume", HelpText = "Store and reuse verified page conversions in this private checkpoint directory")]
            public string CheckpointDirectory { get; set; }

            [Option("audit", HelpText = "Read-only check of an existing Obsidian or portable Markdown session")]
            public string AuditPath { get; set; }

            [Option("retry", HelpText = "Retry flagged pages in an existing Markdown session, backing up notes before replacement")]
            public string RetryPath { get; set; }

            [Option("retry-pages", HelpText = "With --retry, limit repairs to comma-separated 1-based page numbers in the report")]
            public string RetryPages { get; set; }

            [Option("offline", HelpText = "With --retry, verify a previous retry-<id> folder instead of starting Office")]
            public string Offline { get; set; }

            [Option("dry-run", HelpText = "List the --retry selection without starting Office or modifying the session")]
            public bool DryRun { get; set; }

            [Option("ignore-errors", Required = false, HelpText = "Export all notebook event in case of error")]
            public bool IgnoreErrors { get; set; }
        }

        public static int Main(params string[] args)
        {
            // Fix console encoding
            Console.OutputEncoding = System.Text.Encoding.UTF8;

            // Run main app code
            try
            {
                return Parser.Default.ParseArguments<Options>(args).MapResult(RunOptions,
                    errors => errors.All(e => e is HelpRequestedError or VersionRequestedError) ? 0 : 1);
            }
            catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException)
            {
                Console.Error.WriteLine(ex.Message);
                return 1;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Runtime.InteropServices.COMException)
            {
                Console.Error.WriteLine(ex.Message);
                return 5;
            }
            finally
            {
                if (!AppSettings.Debug && !AppSettings.KeepOneNoteTempFiles) TemporaryNotebook.CleanUp();
                OneNoteApp.CleanUp();
                Log.CloseAndFlush();
            }
        }

        private static int RunOptions(Options opts)
        {
            if (opts.AuditPath != null)
            {
                if (string.IsNullOrWhiteSpace(opts.AuditPath) || opts.RetryPath != null || opts.Offline != null ||
                    opts.RetryPages != null || opts.DryRun || opts.AllNotebooks || opts.NotebookName != null ||
                    opts.SectionName != null || opts.PageName != null || opts.ExportFormat != null ||
                    opts.CheckpointDirectory != null || opts.Debug || opts.IgnoreErrors)
                    throw new InvalidDataException("Use --audit SESSION without retry or export options.");
                return new RetrySession(opts.AuditPath, mode: RetrySession.Mode.Inspect).Audit();
            }
            if (((opts.RetryPages != null || opts.DryRun || opts.Offline != null) && opts.RetryPath == null) ||
                (opts.RetryPath != null && (string.IsNullOrWhiteSpace(opts.RetryPath) || opts.AllNotebooks ||
                opts.NotebookName != null || opts.SectionName != null || opts.PageName != null ||
                opts.ExportFormat != null || opts.CheckpointDirectory != null)))
            {
                Console.Error.WriteLine("Use --retry SESSION [--offline retry-ID] [--retry-pages 1,2] [--dry-run] without notebook, format or --resume options.");
                return 1;
            }
            var retry = opts.RetryPath == null ? null : new RetrySession(opts.RetryPath, opts.RetryPages,
                opts.Offline == null ? RetrySession.Mode.Online : RetrySession.Mode.Offline);
            if (opts.Offline != null) return ExitCode(retry.Offline(opts.Offline, opts.DryRun));
            if (opts.DryRun)
            {
                retry.Preview();
                return 0;
            }
            if ((opts.RetryPath == null && opts.NoInput && ((!opts.AllNotebooks && string.IsNullOrWhiteSpace(opts.NotebookName)) || string.IsNullOrEmpty(opts.ExportFormat)))
                || (!string.IsNullOrEmpty(opts.PageName) && string.IsNullOrEmpty(opts.SectionName))
                || (!string.IsNullOrEmpty(opts.SectionName) && (opts.AllNotebooks || string.IsNullOrEmpty(opts.NotebookName))))
            {
                Console.Error.WriteLine("Invalid selection. Use -n NAME [-s SECTION [-p PAGE]] or --all-notebooks, and specify -f with --no-input.");
                return 1;
            }
            AppSettings.LoadAppSettings();
            AppSettings.Debug = opts.Debug;
            AppSettings.CheckpointDirectory = opts.CheckpointDirectory;
            InitLogger();
            if (retry != null) opts.NoInput = true;
            if (!string.IsNullOrEmpty(opts.ExportFormat) && ExportFormatSelectionForm(opts.ExportFormat) == ExportFormat.Undefined)
                return 1;
            Log.Information("Pandoc: {Path}", ConverterService.PandocPath());
            if (OperatingSystem.IsWindows() && Type.GetTypeFromProgID("Word.Application") == null)
            {
                Log.Error("Word desktop is not registered. Install Word before exporting.");
                return 1;
            }

            try
            {
                OneNoteApp.RenewInstance();
                Log.Debug("OneNote instance renewed successfully");
            }
            catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or PlatformNotSupportedException)
            {
                Log.Error(Localizer.GetString("ErrorPreventToCommunicateWithOneNote"));
                Log.Debug("Exception details: {Exception}", ex.ToString());

                if (!opts.NoInput && !opts.IgnoreErrors)
                {
                    Log.Information(Localizer.GetString("PressEnter"));
                    Console.ReadLine();
                }

                return 2;
            }

            if (retry != null)
            {
                var result = retry.Run(OneNoteApp.Instance.GetNotebooks());
                if (result.NoteBookExportErrorMessage != null) Log.Error("{Message}", result.NoteBookExportErrorMessage);
                return ExitCode(result);
            }

            WelcomeScreen(opts);

            IList<Notebook> notebookToProcess;

            if (!opts.AllNotebooks)
            {
                if (string.IsNullOrEmpty(opts.NotebookName))
                {
                    // Request user to select notebooks to export
                    notebookToProcess = NotebookSelectionForm();
                }
                else
                {
                    // Notebook name provided in args
                    notebookToProcess = GetNotebookFromName(opts.NotebookName);
                }
            }
            else
            {
                // if all-notebooks specified get all notebooks.
                notebookToProcess = OneNoteApp.Instance.GetNotebooks();
            }

            if (notebookToProcess.Count == 0)
            {
                return 1;
            }

            ExportFormat exportFormat = ExportFormatSelectionForm(opts.ExportFormat);

            if (exportFormat == ExportFormat.Undefined)
            {
                return 1;
            }

            if (!opts.NoInput)
                UpdateSettingsForm();

            var exportService = ExportServiceFactory.GetExportService(exportFormat);
            var status = 0;

            foreach (Notebook notebook in notebookToProcess)
            {
                if (OneNoteApp.Instance == null) OneNoteApp.RenewInstance();
                Log.Information("\n***************************************");
                Log.Information(Localizer.GetString("StartExportingNotebook"), notebook.Title);
                Log.Information("***************************************");

                var result = exportService.ExportNotebook(notebook, opts.SectionName, opts.PageName);
                foreach (var issue in result.Issues) Log.Warning("{Issue}", issue);
                status = Math.Max(status, ExitCode(result));

                if (!string.IsNullOrEmpty(result.NoteBookExportErrorMessage))
                {
                    // Unable to finalize notebook export

                    // Highlight error message
                    Console.BackgroundColor = ConsoleColor.DarkMagenta;
                    Log.Error(result.NoteBookExportErrorMessage);
                    Console.BackgroundColor = ConsoleColor.Black;

                    if (!opts.NoInput)
                    {
                        Log.Information(Localizer.GetString("PressEnter"));
                        Console.ReadLine();
                    }
                }
                else if (!result.Complete)
                {
                    Log.Information("");
                    // Highlight error message
                    Console.BackgroundColor = ConsoleColor.DarkMagenta;
                    Log.Warning(string.Format(Localizer.GetString("ExportEndedWithErrors"), Path.GetFullPath(notebook.ExportFolder), result.PagesOnError, loggerFilename));
                    Console.BackgroundColor = ConsoleColor.Black;
                    Log.Information("");

                    if (!opts.NoInput)
                    {
                        Log.Information(Localizer.GetString("PressEnter"));
                        Console.ReadLine();
                    }
                }
                else
                {
                    Log.Information("");
                    Log.Information(Localizer.GetString("ExportSuccessful"), Path.GetFullPath(notebook.ExportFolder));
                    Log.Information("");
                }
                if (!result.Complete && !opts.IgnoreErrors) break;
            }

            if (!opts.NoInput)
            {
                if (notebookToProcess.Count == 1)
                {
                    var book = notebookToProcess[0];
                    Process.Start(new ProcessStartInfo("explorer.exe")
                    {
                        ArgumentList = { status == 0 ? book.ExportFolder : book.SessionFolder }
                    });
                }

                Log.Information(Localizer.GetString("EndOfExport"));
                Console.ReadLine();
            }
            return status;
        }

        private static int ExitCode(NotebookExportResult result) =>
            result.Complete ? 0 : result.NoteBookExportErrorCode != null ? 5 : result.PagesOnError > 0 ? 3 : 4;

        private static void UpdateSettingsForm()
        {
            Log.Information(Localizer.GetString("DoYouWantToUpdateSettings"));

            var editSettings = Console.ReadLine();

            if (string.Equals(editSettings, Localizer.GetString("YesAnswer"), StringComparison.CurrentCultureIgnoreCase))
            {
                var process = new Process();
                process.StartInfo.FileName = "notepad.exe";
                process.StartInfo.ArgumentList.Add(Path.Combine(AppContext.BaseDirectory, "appSettings.json"));
                process.Start();
                process.WaitForExit();
                AppSettings.LoadAppSettings();
            }
        }

        private static void WelcomeScreen(Options opts)
        {
            var assemblyVersion = Assembly.GetExecutingAssembly().GetName().Version;

            Log.Debug($"CurrentCulture : {CultureInfo.CurrentCulture}");
            Log.Debug($"OneNoteMdExporter version {assemblyVersion}");

            Log.Information("-----------------------");
            Log.Information("- OneNote Md Exporter -");
            Log.Information($"       v{assemblyVersion}");
            Log.Information("-----------------------\n");

            Log.Information(Localizer.GetString("WelcomeMessage"));
            Console.BackgroundColor = ConsoleColor.DarkMagenta;
            Log.Information(Localizer.GetString("WelcomeMessageWarn"));
            Console.BackgroundColor = ConsoleColor.Black;
            Log.Information(Localizer.GetString("PressEnter"));


            if (!opts.NoInput)
                Console.ReadLine();
        }

        private static ExportFormat ExportFormatSelectionForm(string optsExportFormat = "")
        {
            if (string.IsNullOrEmpty(optsExportFormat))
            {
                Log.Information(Localizer.GetString("ChooseExportFormat"));
                Log.Information(Localizer.GetString("ChooseExportFormat1"));
                Log.Information(Localizer.GetString("ChooseExportFormat2"));
                Log.Information(Localizer.GetString("ChooseExportFormat3"));

                optsExportFormat = Console.ReadLine();

                Log.Information("");
            }

            ExportFormat exportFormat;

            // Select 1st option by default
            if (optsExportFormat == "")
            {
                exportFormat = ExportFormat.Markdown;
                Console.CursorTop -= 2;
                Console.WriteLine("1\n");
            }
            else if (!Enum.TryParse(optsExportFormat, true, out exportFormat) || !Enum.IsDefined(exportFormat))
            {
                Log.Information(Localizer.GetString("BadInput"));
                return ExportFormat.Undefined;
            }

            Log.Debug($"Format chosen: {exportFormat}");

            return exportFormat;
        }

        private static List<Notebook> GetNotebookFromName(string notebookName)
        {
            var notebook = OneNoteApp.Instance.GetNotebooks().Where(n => n.Title == notebookName).ToList(); // can be optimized

            if (notebook.Count == 0)
                Log.Information(Localizer.GetString("NotebookNameNotFound"), notebookName);

            return notebook;
        }

        private static IList<Notebook> NotebookSelectionForm()
        {
            var notebooks = OneNoteApp.Instance.GetNotebooks();

            Log.Information("\n***************************************");
            Log.Information(Localizer.GetString("NotebookFounds"), notebooks.Count);
            Log.Information("***************************************\n");

            Log.Information(Localizer.GetString("PleaseChooseNotebookToExport"));
            
            Log.Information(Localizer.GetString("ExportAllNotebooks"));

            for (int i = 1; i <= notebooks.Count; i++)
            {
                Log.Information(Localizer.GetString("ExportNotebookPositionX"), i, notebooks.ElementAt(i - 1).Title);
            }

            var input = Console.ReadLine();
            var inputInt = input.Split(",").Select(s => int.TryParse(s, out var notebookNbr) ? notebookNbr : -1).Where(i => i >= 0).ToList();

            if (inputInt.Contains(0))
            {
                return notebooks;
            }
            else
            {
                var notebooksResult = inputInt.Where(i => i <= notebooks.Count).Select(i => notebooks.ElementAt(i - 1)).ToList();

                if (notebooksResult.Count == 0)
                    Log.Information(Localizer.GetString("NotebookNotFound"));

                return notebooksResult;
            }
        }

        private static void InitLogger()
        {
            var logLevel = AppSettings.Debug ? Serilog.Events.LogEventLevel.Debug : Serilog.Events.LogEventLevel.Information;
            
            Log.Logger = new LoggerConfiguration()
               .MinimumLevel.Is(logLevel)  // Set the minimum level for all sinks
               .WriteTo.File(loggerFilename, restrictedToMinimumLevel: logLevel, outputTemplate: "[{Timestamp:HH:mm:ss} {Level:u3}] {Message:lj}{NewLine}{Exception}")
               .WriteTo.Console(restrictedToMinimumLevel: logLevel, outputTemplate: "{Message:lj}{NewLine}")
               .CreateLogger();

            Log.Debug("Logger initialized with level: {LogLevel}", logLevel);
        }
    }
}