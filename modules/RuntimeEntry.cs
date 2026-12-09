using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace SemanticDrawings
{
    public sealed class LaunchOptions
    {
        public const int DefaultTimeoutSeconds = 600;
        private const int MinimumTimeoutSeconds = 30;
        private const int MaximumTimeoutSeconds = 3600;
        public string SourceDirectory, InputPath, OutputDirectory, TemplatesDirectory;
        public string Paper = "auto", Filter = "", DesignationPattern = ModelNaming.DefaultPattern, ProgressFile = "";
        public string ApiPath = "";
        public int TimeoutSeconds = DefaultTimeoutSeconds;
        public bool Pdf, RetryFailed, Reset, CompileOnly, CacheCheck, CacheWrite;
        public bool ExportPdfOnly;

        public static LaunchOptions Parse(string[] arguments)
        {
            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var flags = new HashSet<string>(new[] { "pdf", "retryfailed", "reset", "compileonly", "cachecheck", "cachewrite", "exportpdf" }, StringComparer.OrdinalIgnoreCase);
            var names = new HashSet<string>(new[] { "source", "input", "out", "templates", "paper", "filter", "designationpattern", "progress", "timeout", "api" }, StringComparer.OrdinalIgnoreCase);
            foreach (string argument in arguments)
            {
                int separator = argument.IndexOf(':');
                string name = argument.StartsWith("/") ? argument.Substring(1, (separator < 0 ? argument.Length : separator) - 1) : "";
                if (!names.Contains(name) && !flags.Contains(name))
                {
                    throw new ArgumentException("Unknown option: " + argument);
                }
                if (values.ContainsKey(name) || (flags.Contains(name) && separator >= 0))
                {
                    throw new ArgumentException("Duplicate or invalid option: /" + name);
                }
                values.Add(name, separator < 0 ? "" : argument.Substring(separator + 1));
            }
            Func<string, string, string> read = (name, fallback) => values.ContainsKey(name) ? values[name] : fallback;
            var options = new LaunchOptions();
            options.SourceDirectory = Path.GetFullPath(read("source", AppDomain.CurrentDomain.BaseDirectory));
            options.InputPath = read("input", "");
            options.OutputDirectory = read("out", "");
            options.TemplatesDirectory = read("templates", "");
            options.Paper = read("paper", "auto").ToUpperInvariant();
            if (options.Paper == "AUTO")
            {
                options.Paper = "auto";
            }
            if (!new[] { "auto", "A4", "A3", "A2", "A1" }.Contains(options.Paper))
            {
                throw new ArgumentException("Paper must be auto, A4, A3, A2 or A1.");
            }
            if (!int.TryParse(read("timeout", DefaultTimeoutSeconds.ToString(CultureInfo.InvariantCulture)), NumberStyles.Integer, CultureInfo.InvariantCulture, out options.TimeoutSeconds)
                || options.TimeoutSeconds < MinimumTimeoutSeconds || options.TimeoutSeconds > MaximumTimeoutSeconds)
            {
                throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Timeout must be an integer from {0} to {1} seconds.", MinimumTimeoutSeconds, MaximumTimeoutSeconds));
            }
            options.Filter = read("filter", "");
            options.DesignationPattern = read("designationpattern", ModelNaming.DefaultPattern);
            options.ProgressFile = read("progress", "");
            options.Pdf = values.ContainsKey("pdf");
            options.RetryFailed = values.ContainsKey("retryfailed");
            options.Reset = values.ContainsKey("reset");
            options.CompileOnly = values.ContainsKey("compileonly");
            options.CacheCheck = values.ContainsKey("cachecheck");
            options.CacheWrite = values.ContainsKey("cachewrite");
            options.ApiPath = read("api", "");
            options.ExportPdfOnly = values.ContainsKey("exportpdf");
            if (options.ExportPdfOnly && new[] { "paper", "templates", "filter", "designationpattern", "pdf", "retryfailed", "reset" }.Any(values.ContainsKey))
            {
                throw new ArgumentException("Drawing generation options cannot be used for PDF-only export.");
            }
            if (!options.CompileOnly && !options.CacheCheck && !options.CacheWrite && string.IsNullOrWhiteSpace(options.InputPath))
            {
                throw new ArgumentException("Input model or folder is required. Use /help.");
            }
            if (options.OutputDirectory.Length == 0)
            {
                if (options.ExportPdfOnly && !options.CompileOnly && !options.CacheCheck && !options.CacheWrite)
                {
                    throw new ArgumentException("Output folder is required for PDF export. Use /out:FOLDER.");
                }
                options.OutputDirectory = Path.Combine(options.SourceDirectory, "build", "output_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture));
            }
            if (options.TemplatesDirectory.Length == 0)
            {
                options.TemplatesDirectory = Path.Combine(options.SourceDirectory, "templates");
            }
            return options;
        }
    }

    public static class RuntimeEntry
    {
        private const int ExitFailure = 1;
        private const int ExitCacheMiss = 2;
        private const string CacheManifest = "generator.signature";
        private const string ApiFileName = "SolidWorks.Interop.sldworks.dll";
        private const string CacheVersion = "semantic-runtime-v1";
        private const string ProgressPrefix = "/progress:";

        private static string CacheSignature(LaunchOptions options)
        {
            if (!File.Exists(options.ApiPath))
            {
                throw new FileNotFoundException("The installed SolidWorks API assembly is required for cache validation.");
            }
            string executable = System.Reflection.Assembly.GetExecutingAssembly().Location;
            string localApi = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ApiFileName);
            // Include the actual binary and both API copies, not just source dates.
            return CacheVersion + "\n" + ComputeFingerprint(options.SourceDirectory) + "\n"
                + Runner.Hash(options.ApiPath) + "\n" + Runner.Hash(executable) + "\n" + Runner.Hash(localApi);
        }

        public static string ComputeFingerprint(string sourceDirectory)
        {
            var files = Directory.GetFiles(Path.Combine(sourceDirectory, "modules"), "*.cs")
                .Concat(new[] { Path.Combine(sourceDirectory, "launcher.vbs"), Path.Combine(sourceDirectory, "export-pdf.vbs"),
                    Path.Combine(sourceDirectory, "tools", "launcher-runtime.vbs") }).OrderBy(path => path, StringComparer.OrdinalIgnoreCase);
            string hashes = string.Concat(files.Select(Runner.Hash));
            using (var digest = SHA256.Create())
            {
                return BitConverter.ToString(digest.ComputeHash(Encoding.UTF8.GetBytes(hashes))).Replace("-", "").ToLowerInvariant();
            }
        }

        [STAThread]
        public static int Main(string[] arguments)
        {
            string progressPath = arguments.Where(argument => argument.StartsWith(ProgressPrefix, StringComparison.OrdinalIgnoreCase))
                .Select(argument => argument.Substring(ProgressPrefix.Length)).FirstOrDefault() ?? "";
            try
            {
                var options = LaunchOptions.Parse(arguments);
                if (options.CacheCheck || options.CacheWrite)
                {
                    string manifest = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, CacheManifest);
                    string signature = CacheSignature(options);
                    if (options.CacheCheck)
                    {
                        return File.Exists(manifest) && File.ReadAllText(manifest, Encoding.UTF8) == signature ? 0 : ExitCacheMiss;
                    }
                    File.WriteAllText(manifest, signature, Encoding.UTF8);
                    return 0;
                }
                Runner.CodeFingerprint = ComputeFingerprint(options.SourceDirectory);
                if (options.CompileOnly)
                {
                    Console.WriteLine("Generator compilation verified. SolidWorks was not started.");
                    Console.WriteLine("Fingerprint: " + Runner.CodeFingerprint);
                    return 0;
                }
                Runner.ProgressFile = options.ProgressFile;
                if (Runner.ProgressFile.Length > 0)
                {
                    Console.SetOut(TextWriter.Null);
                }
                if (options.ExportPdfOnly)
                {
                    return PdfExportRunner.Run(options.InputPath, options.OutputDirectory, options.TimeoutSeconds);
                }
                return Runner.Run(options.InputPath, options.OutputDirectory, options.TemplatesDirectory, options.Paper,
                    options.Filter, options.Pdf, options.RetryFailed, options.Reset, options.TimeoutSeconds, options.DesignationPattern);
            }
            catch (Exception error)
            {
                string message = "ERROR: " + error.Message;
                if (progressPath.Length == 0 || !Runner.WriteProgressMirror(progressPath, message))
                {
                    Console.Error.WriteLine(message);
                }
                return ExitFailure;
            }
        }
    }
}
