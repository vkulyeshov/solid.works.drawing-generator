using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;
using Environment = System.Environment;
using Timer = System.Threading.Timer;

namespace SemanticDrawings
{
    public sealed class PdfExportJob
    {
        public string Drawing, RelativePath, Pdf, Status = "PENDING", Error;
        public int OpenWarnings, ExportWarnings;
        public double ElapsedSeconds;
    }

    public static class PdfExportRunner
    {
        private const int DuplicateHashCharacters = 12;
        private const int MaximumDuplicateStem = 200;
        private const int ReadOnlyOpen = 2;
        private const int MillisecondsPerSecond = 1000;
        private const int HeartbeatSeconds = 15;
        private const int JobActive = 0;
        private const int JobFinished = 1;
        private const int JobTimedOut = 2;
        private const int ExitPartialFailure = 2;

        public static List<PdfExportJob> Plan(string input, string output)
        {
            input = Path.GetFullPath(input);
            output = Path.GetFullPath(output);
            if (!Directory.Exists(input))
            {
                throw new DirectoryNotFoundException("Input drawing folder was not found: " + input);
            }
            string prefix = input.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            string outputPrefix = output.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            bool nestedOutput = outputPrefix.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) && !outputPrefix.Equals(prefix, StringComparison.OrdinalIgnoreCase);
            var jobs = Directory.EnumerateFiles(input, "*", SearchOption.AllDirectories)
                .Where(path => Path.GetExtension(path).Equals(".slddrw", StringComparison.OrdinalIgnoreCase)
                    && !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal)
                    && !(nestedOutput && path.StartsWith(outputPrefix, StringComparison.OrdinalIgnoreCase)))
                .Select(path => new PdfExportJob { Drawing = path, RelativePath = path.Substring(prefix.Length) })
                .OrderBy(job => job.RelativePath, StringComparer.OrdinalIgnoreCase).ToList();
            foreach (var group in jobs.GroupBy(job => Path.GetFileNameWithoutExtension(job.Drawing), StringComparer.OrdinalIgnoreCase))
            {
                bool duplicate = group.Count() > 1;
                foreach (var job in group)
                {
                    string stem = Path.GetFileNameWithoutExtension(job.Drawing);
                    if (duplicate)
                    {
                        using (var hash = SHA256.Create())
                        {
                            string relative = job.RelativePath.Replace(Path.DirectorySeparatorChar, '/').ToUpperInvariant();
                            string suffix = BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(relative))).Replace("-", "").ToLowerInvariant().Substring(0, DuplicateHashCharacters);
                            stem = stem.Substring(0, Math.Min(MaximumDuplicateStem, stem.Length)) + "__" + suffix;
                        }
                    }
                    job.Pdf = Path.Combine(output, stem + ".pdf");
                }
            }
            if (jobs.GroupBy(job => job.Pdf, StringComparer.OrdinalIgnoreCase).Any(group => group.Count() > 1))
            {
                throw new IOException("Drawing names produce conflicting PDF paths; use separate input folders.");
            }
            return jobs;
        }

        public static int Run(string input, string output, int timeoutSeconds)
        {
            return Runner.WithExclusiveSession(() => RunCore(input, output, timeoutSeconds));
        }

        private static void SaveReport(string output, string input, List<PdfExportJob> jobs)
        {
            var json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            string path = Path.Combine(output, "pdf-export-results.json");
            string temporary = path + ".tmp";
            File.WriteAllText(temporary, json.Serialize(new { Input = input, Jobs = jobs }), Encoding.UTF8);
            if (File.Exists(path))
            {
                File.Replace(temporary, path, null);
            }
            else
            {
                File.Move(temporary, path);
            }
        }

        private static int RunCore(string input, string output, int timeoutSeconds)
        {
            if (timeoutSeconds <= 0)
            {
                throw new ArgumentOutOfRangeException("timeoutSeconds");
            }
            input = Path.GetFullPath(input);
            output = Path.GetFullPath(output);
            var jobs = Plan(input, output);
            Directory.CreateDirectory(output);
            var logGate = new object();
            Action<string> log = message =>
            {
                lock (logGate)
                {
                    string line = DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) + " " + message;
                    File.AppendAllText(Path.Combine(output, "pdf-export.log"), line + Environment.NewLine, Encoding.UTF8);
                    if (Runner.ProgressFile.Length == 0 || !Runner.WriteProgressMirror(Runner.ProgressFile, line))
                    {
                        Console.WriteLine(line);
                    }
                }
            };
            SaveReport(output, input, jobs);
            log("PDF export: input=" + input + "; output=" + output + "; drawings=" + jobs.Count);
            NativeHost host = null;
            try
            {
                for (int index = 0; index < jobs.Count; index++)
                {
                    var job = jobs[index];
                    var clock = Stopwatch.StartNew();
                    string sourceHash = null;
                    try
                    {
                        sourceHash = Runner.Hash(job.Drawing);
                        log("[" + (index + 1) + "/" + jobs.Count + "] EXPORT " + job.RelativePath + " -> " + Path.GetFileName(job.Pdf));
                        if (host == null || !host.Alive)
                        {
                            if (host != null)
                            {
                                host.Dispose();
                            }
                            log("STAGE starting dedicated SolidWorks");
                            host = new NativeHost();
                            log("SOLIDWORKS PID=" + host.ProcessId);
                        }
                        ExportOne(host, job, timeoutSeconds, clock, log);
                        job.Status = "DONE";
                    }
                    catch (Exception error)
                    {
                        job.Status = "FAILED";
                        job.Error = error.Message;
                        log("FAIL " + job.RelativePath + " | " + error.Message);
                    }
                    finally
                    {
                        if (sourceHash != null)
                        {
                            try
                            {
                                if (!File.Exists(job.Drawing) || Runner.Hash(job.Drawing) != sourceHash)
                                {
                                    throw new IOException("The source drawing changed during export: " + job.Drawing);
                                }
                            }
                            catch (IOException error)
                            {
                                job.Status = "FAILED";
                                job.Error = error.Message;
                                log("FAIL " + job.Error);
                            }
                            catch (UnauthorizedAccessException error)
                            {
                                job.Status = "FAILED";
                                job.Error = error.Message;
                                log("FAIL " + job.Error);
                            }
                        }
                        job.ElapsedSeconds = clock.Elapsed.TotalSeconds;
                        SaveReport(output, input, jobs);
                    }
                    log("[" + (index + 1) + "/" + jobs.Count + "] " + job.Status + " " + job.RelativePath);
                }
            }
            finally
            {
                if (host != null)
                {
                    host.Dispose();
                }
            }
            int failed = jobs.Count(job => job.Status == "FAILED");
            log("FINISHED exported=" + jobs.Count(job => job.Status == "DONE") + "; failed=" + failed);
            return failed == 0 ? 0 : ExitPartialFailure;
        }

        private static void ExportOne(NativeHost host, PdfExportJob job, int timeoutSeconds, Stopwatch clock, Action<string> log)
        {
            int phase = JobActive;
            using (var deadline = new Timer(ignored =>
            {
                if (Interlocked.CompareExchange(ref phase, JobTimedOut, JobActive) == JobActive)
                {
                    host.Abort();
                }
            }, null, timeoutSeconds * MillisecondsPerSecond, Timeout.Infinite))
            using (var heartbeat = new Timer(ignored =>
            {
                if (Volatile.Read(ref phase) == JobActive)
                {
                    try
                    {
                        log("[running " + (int)clock.Elapsed.TotalSeconds + "s] Exporting " + job.RelativePath);
                    }
                    catch (IOException)
                    {
                    }
                    catch (UnauthorizedAccessException)
                    {
                    }
                }
            }, null, HeartbeatSeconds * MillisecondsPerSecond, HeartbeatSeconds * MillisecondsPerSecond))
            {
                try
                {
                    host.Application.SetCurrentWorkingDirectory(Path.GetDirectoryName(job.Drawing));
                    int error = 0, warning = 0;
                    var document = host.Application.OpenDoc6(job.Drawing, SwApi.DrawingDocument, SwApi.OpenSilent | ReadOnlyOpen, "", ref error, ref warning) as ModelDoc2;
                    job.OpenWarnings = warning;
                    if (document == null)
                    {
                        throw new InvalidOperationException("Cannot open drawing; error flags=" + error + "; warning flags=" + warning);
                    }
                    document.Visible = true;
                    host.Application.ActivateDoc3(document.GetTitle(), false, 0, ref error);
                    job.ExportWarnings = PdfExport.Save(host.Application, document, job.Pdf, true);
                    if (warning != 0 || job.ExportWarnings != 0)
                    {
                        log("WARN " + job.RelativePath + "; open=" + warning + "; PDF=" + job.ExportWarnings);
                    }
                }
                catch
                {
                    if (Volatile.Read(ref phase) == JobTimedOut)
                    {
                        throw new TimeoutException("PDF export exceeded " + timeoutSeconds + " seconds.");
                    }
                    throw;
                }
                finally
                {
                    Interlocked.CompareExchange(ref phase, JobFinished, JobActive);
                    if (host.Alive)
                    {
                        log("STAGE closing owned PDF documents");
                        host.CloseOwnedDocuments(log);
                    }
                }
            }
            if (phase == JobTimedOut)
            {
                throw new TimeoutException("PDF export exceeded " + timeoutSeconds + " seconds.");
            }
        }
    }
}
