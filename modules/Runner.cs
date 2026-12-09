using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;
using Environment = System.Environment;
using Timer = System.Threading.Timer;

namespace SemanticDrawings
{
    public sealed class JobState
    {
        public string Model, Source, SourceHash, Status, Error;
        public double ElapsedSeconds;
        public DrawingResult Result;
    }

    public sealed class RunState
    {
        public string Input, Signature;
        public string[] Requested;
        public Dictionary<string, JobState> Jobs = new Dictionary<string, JobState>(StringComparer.OrdinalIgnoreCase);
    }

    public static class Runner
    {
        public const string SessionMutexName = "Local\\SolidWorks.SemanticDrawings.Generation";
        public static string ProgressFile = "";
        public static string CodeFingerprint = "local-test";
        public static bool WriteProgressMirror(string path, string line)
        {
            try
            {
                File.AppendAllText(path, line + Environment.NewLine, Encoding.UTF8);
                return true;
            }
            catch (IOException)
            {
                return false;
            }
        }

        private const int SilentOpen = 1;
        private const int PartDocument = 1;
        private const int AssemblyDocument = 2;
        private const int JobActive = 0;
        private const int JobFinished = 1;
        private const int JobTimedOut = 2;
        private const int MillisecondsPerSecond = 1000;
        private const int HeartbeatMilliseconds = 15000;
        private static readonly JavaScriptSerializer Json = new JavaScriptSerializer
        {
            MaxJsonLength = int.MaxValue
        };
        public static string Hash(string file)
        {
            using (var algorithm = SHA256.Create())
            {
                using (var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    return BitConverter.ToString(algorithm.ComputeHash(stream)).Replace("-", "").ToLowerInvariant();
                }
            }
        }

        private static bool IsModel(string path)
        {
            if (Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
            {
                return false;
            }

            string extension = Path.GetExtension(path);
            return extension.Equals(".sldprt", StringComparison.OrdinalIgnoreCase) || extension.Equals(".sldasm", StringComparison.OrdinalIgnoreCase);
        }

        private static string Code(string name)
        {
            return ModelNaming.Prefix(name);
        }

        private static void Save(string path, RunState state)
        {
            string temp = path + ".tmp";
            File.WriteAllText(temp, Json.Serialize(state), Encoding.UTF8);
            if (File.Exists(path))
            {
                File.Replace(temp, path, null);
            }
            else
            {
                File.Move(temp, path);
            }
        }

        private static void Remap(SldWorks sw, string models, Action<string> log)
        {
            string[] files = Directory.GetFiles(models);
            foreach (string file in files.Where(IsModel))
            {
                var dependencies = sw.GetDocumentDependencies2(file, false, false, false) as Array;
                if (dependencies == null)
                {
                    continue;
                }

                for (int index = 1; index < dependencies.Length; index += 2)
                {
                    string oldPath = Convert.ToString(dependencies.GetValue(index));
                    if (string.IsNullOrWhiteSpace(oldPath))
                    {
                        continue;
                    }

                    string next = Path.Combine(models, Path.GetFileName(oldPath));
                    if (!File.Exists(next))
                    {
                        var matches = files.Where(item => Code(oldPath).Length > 0 && Code(item) == Code(oldPath) && Path.GetExtension(item).Equals(Path.GetExtension(oldPath), StringComparison.OrdinalIgnoreCase)).ToArray();
                        if (matches.Length == 1)
                        {
                            next = matches[0];
                        }
                    }

                    if (!File.Exists(next))
                    {
                        log("SKIP missing reference: " + oldPath + " | owner=" + Path.GetFileName(file));
                        continue;
                    }

                    if (!string.Equals(next, oldPath, StringComparison.OrdinalIgnoreCase) && !sw.ReplaceReferencedDocument(file, oldPath, next))
                    {
                        log("WARN cannot remap copied reference: " + oldPath + " -> " + next);
                    }
                }
            }
        }

        public static int Run(string input, string output, string templateDirectory, string paper, string filter, bool exportPdf, bool retryFailed, bool reset, int timeoutSeconds, string designationPattern = ModelNaming.DefaultPattern)
        {
            return WithExclusiveSession(() => RunCore(input, output, templateDirectory, paper, filter, exportPdf, retryFailed, reset, timeoutSeconds, designationPattern));
        }

        public static int WithExclusiveSession(Func<int> work)
        {
            using (var gate = new Mutex(false, SessionMutexName))
            {
                bool acquired = false;
                try
                {
                    try
                    {
                        acquired = gate.WaitOne(0);
                    }
                    catch (AbandonedMutexException)
                    {
                        acquired = true;
                    }

                    if (!acquired)
                    {
                        throw new InvalidOperationException("Another semantic generator is already running. Wait for it to finish.");
                    }

                    return work();
                }
                finally
                {
                    if (acquired)
                    {
                        gate.ReleaseMutex();
                    }
                }
            }
        }

        private static HashSet<string> SelectModels(SldWorks sw, string input, string models)
        {
            var selected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (Directory.Exists(input))
            {
                foreach (string file in Directory.GetFiles(models).Where(IsModel))
                {
                    selected.Add(Path.GetFileName(file));
                }

                return selected;
            }

            var pending = new Queue<string>();
            pending.Enqueue(Path.GetFileName(input));
            while (pending.Count > 0)
            {
                string name = pending.Dequeue();
                if (!selected.Add(name))
                {
                    continue;
                }

                string path = Path.Combine(models, name);
                if (!File.Exists(path) || !Path.GetExtension(path).Equals(".sldasm", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var dependencies = sw.GetDocumentDependencies2(path, false, false, false) as Array;
                if (dependencies == null)
                {
                    continue;
                }

                for (int index = 1; index < dependencies.Length; index += 2)
                {
                    string dependency = Path.Combine(models, Path.GetFileName(Convert.ToString(dependencies.GetValue(index))));
                    if (File.Exists(dependency) && IsModel(dependency))
                    {
                        pending.Enqueue(Path.GetFileName(dependency));
                    }
                }
            }

            return selected;
        }

        private static int RunCore(string input, string output, string templateDirectory, string paper, string filter, bool exportPdf, bool retryFailed, bool reset, int timeoutSeconds, string designationPattern)
        {
            var naming = new ModelNaming(designationPattern);
            input = Path.GetFullPath(input);
            output = Path.GetFullPath(output);
            templateDirectory = Path.GetFullPath(templateDirectory);
            if (!Directory.Exists(input) && !File.Exists(input))
            {
                throw new FileNotFoundException("Input model or folder not found.", input);
            }

            if (timeoutSeconds < 30)
            {
                throw new ArgumentException("TimeoutSeconds must be at least 30.");
            }

            string sourceRoot = Directory.Exists(input) ? input : Path.GetDirectoryName(input);
            if (output.Equals(sourceRoot, StringComparison.OrdinalIgnoreCase) || sourceRoot.StartsWith(output.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("Output must not contain the source folder.");
            }

            Directory.CreateDirectory(output);
            string models = Path.Combine(output, "Models");
            Directory.CreateDirectory(models);
            string checkpoint = Path.Combine(output, "generation-state.json");
            var logGate = new object ();
            Action<string> log = message =>
            {
                lock (logGate)
                {
                    string line = DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) + " " + message;
                    Console.WriteLine(line);
                    File.AppendAllText(Path.Combine(output, "generation.log"), line + Environment.NewLine, Encoding.UTF8);
                    if (!string.IsNullOrEmpty(ProgressFile))
                    {
                        // A console reader can briefly lock this disposable mirror.
                        // The durable generation log above remains authoritative.
                        WriteProgressMirror(ProgressFile, line);
                    }
                }
            };
            string signature = "semantic-v2|" + paper + "|pdf=" + exportPdf + "|designation=" + designationPattern;
            RunState state = File.Exists(checkpoint) && !reset ? Json.Deserialize<RunState>(File.ReadAllText(checkpoint, Encoding.UTF8)) : new RunState
            {
                Input = input,
                Signature = signature
            };
            if (state.Input != input || state.Signature != signature)
            {
                throw new InvalidOperationException("Checkpoint input or settings changed. Use another output folder or -Reset.");
            }

            var originals = Directory.GetFiles(sourceRoot, "*", SearchOption.AllDirectories).Where(path => IsModel(path) && !Path.GetFullPath(path).StartsWith(output.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase)).ToArray();
            var hashes = originals.ToDictionary(path => path, Hash);
            var copied = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string source in originals)
            {
                string name = Path.GetFileName(source);
                if (copied.ContainsKey(name))
                {
                    if (Hash(copied[name]) != hashes[source])
                    {
                        throw new InvalidOperationException("Different source files have the same name: " + name);
                    }

                    continue;
                }

                copied.Add(name, source);
                string destination = Path.Combine(models, name);
                if (!File.Exists(destination) || reset)
                {
                    File.Copy(source, destination, true);
                    File.SetAttributes(destination, FileAttributes.Normal);
                }

                if (!state.Jobs.ContainsKey(name))
                {
                    state.Jobs.Add(name, new JobState { Model = name, Source = source, SourceHash = hashes[source], Status = "PENDING" });
                }
                else if (state.Jobs[name].SourceHash != hashes[source])
                {
                    throw new InvalidOperationException("Source changed since snapshot: " + name + ". Use a new output folder.");
                }
            }

            JobState[] selected = new JobState[0];
            NativeHost host = null;
            try
            {
                HashSet<string> requested;
                if (Directory.Exists(input))
                {
                    requested = new HashSet<string>(state.Jobs.Keys, StringComparer.OrdinalIgnoreCase);
                }
                else if (Path.GetExtension(input).Equals(".sldprt", StringComparison.OrdinalIgnoreCase))
                {
                    requested = new HashSet<string>(new[] { Path.GetFileName(input) }, StringComparer.OrdinalIgnoreCase);
                }
                else if (state.Requested != null)
                {
                    requested = new HashSet<string>(state.Requested, StringComparer.OrdinalIgnoreCase);
                }
                else
                {
                    host = new NativeHost();
                    host.Application.SetCurrentWorkingDirectory(models);
                    Remap(host.Application, models, log);
                    requested = SelectModels(host.Application, input, models);
                }

                state.Requested = requested.ToArray();
                Save(checkpoint, state);
                selected = state.Jobs.Values.Where(job => requested.Contains(job.Model) && (filter.Length == 0 || job.Model.IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0)).OrderBy(job => job.Model).ToArray();
                if (selected.Length == 0)
                {
                    throw new InvalidOperationException("No models match the input and filter.");
                }

                Action<JobState> reportJob = completedJob =>
                {
                    Save(checkpoint, state);
                    int handled = selected.Count(item => item.Status == "DONE" || item.Status == "FAILED" || item.Status == "SKIPPED");
                    log("[" + (100 * handled / Math.Max(1, selected.Length)) + "% " + handled + "/" + selected.Length + "] " + completedJob.Status + " " + completedJob.Model);
                };

                foreach (var job in selected)
                {
                    bool artifactsMissing = job.Status == "DONE" && (job.Result == null || !File.Exists(job.Result.Drawing) || (exportPdf && !File.Exists(job.Result.Pdf)));
                    if (artifactsMissing || (job.Status == "FAILED" && retryFailed))
                    {
                        job.Status = "PENDING";
                    }
                }

                Save(checkpoint, state);
                foreach (var job in selected)
                {
                    if (!naming.HasDesignation(job.Model))
                    {
                        job.Status = "SKIPPED";
                        job.Error = "Standard product: filename does not match the designation prefix filter.";
                        job.Result = null;
                        log("SKIP standard product: " + job.Model);
                        Save(checkpoint, state);
                        continue;
                    }

                    if (!File.Exists(job.Source) || !File.Exists(Path.Combine(models, job.Model)))
                    {
                        job.Status = "SKIPPED";
                        job.Error = "Missing model";
                        log("SKIP missing model: " + job.Source);
                        Save(checkpoint, state);
                        continue;
                    }

                    if (job.Status == "DONE" && job.Result != null && File.Exists(job.Result.Drawing) && (!exportPdf || File.Exists(job.Result.Pdf)))
                    {
                        log("SKIP completed: " + job.Model);
                        continue;
                    }

                    if (job.Status == "FAILED" && !retryFailed)
                    {
                        log("SKIP previous failure: " + job.Model);
                        continue;
                    }

                    try
                    {
                        WorkingModelAccess.RequireFileWriteAccess(Path.Combine(models, job.Model));
                    }
                    catch (IOException error)
                    {
                        job.Status = "FAILED";
                        job.Result = null;
                        job.Error = error.Message;
                        job.ElapsedSeconds = 0;
                        log("FAIL " + job.Model + " | " + job.Error);
                        reportJob(job);
                        continue;
                    }

                    if (host == null || !host.Alive)
                    {
                        if (host != null)
                        {
                            host.Dispose();
                        }

                        log("STAGE starting dedicated SolidWorks");
                        host = new NativeHost();
                        log("SOLIDWORKS PID=" + host.ProcessId);
                        host.Application.SetCurrentWorkingDirectory(models);
                        Remap(host.Application, models, log);
                    }

                    job.Status = "RUNNING";
                    Save(checkpoint, state);
                    log("JOB " + job.Model);
                    ModelDoc2 model = null;
                    var clock = Stopwatch.StartNew();
                    int phase = JobActive;
                    NativeHost ownedHost = host;
                    using (var timeout = new Timer(ignored =>
                    {
                        if (Interlocked.CompareExchange(ref phase, JobTimedOut, JobActive) == JobActive)
                        {
                            ownedHost.Abort();
                        }
                    }, null, timeoutSeconds * MillisecondsPerSecond, Timeout.Infinite))
                    {
                        using (var heartbeat = new Timer(ignored =>
                        {
                            if (Volatile.Read(ref phase) != JobActive)
                            {
                                return;
                            }
                            if (clock.Elapsed.TotalSeconds >= timeoutSeconds
                                && Interlocked.CompareExchange(ref phase, JobTimedOut, JobActive) == JobActive)
                            {
                                ownedHost.Abort();
                            }

                            log("[running " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + "s] " + job.Model);
                        }, null, HeartbeatMilliseconds, HeartbeatMilliseconds))
                        {
                            try
                            {
                                int error = 0, warning = 0;
                                string path = Path.Combine(models, job.Model);
                                log("STAGE opening model");
                                model = host.Application.OpenDoc6(path, Path.GetExtension(path).Equals(".sldasm", StringComparison.OrdinalIgnoreCase) ? AssemblyDocument : PartDocument, SilentOpen, "", ref error, ref warning) as ModelDoc2;
                                if (model == null)
                                {
                                    throw new InvalidOperationException("Cannot open model: " + error);
                                }

                                WorkingModelAccess.RequireDocumentWriteAccess(model, path, log);

                                log("STAGE activating model");
                                model.Visible = true;
                                host.Application.ActivateDoc3(model.GetTitle(), false, 0, ref error);
                                StandardProduct[] missingProducts = new StandardProduct[0];
                                if (model.GetType() == AssemblyDocument)
                                {
                                    missingProducts = AssemblyInventory.MissingTopLevel(model, models);
                                    var components = ((AssemblyDoc)model).GetComponents(false) as object[];
                                    if (components != null)
                                    {
                                        foreach (Component2 component in components)
                                        {
                                            string componentPath = component.GetPathName();
                                            if (!component.IsVirtual && !File.Exists(Path.Combine(models, Path.GetFileName(componentPath))))
                                            {
                                                object bodyInfo;
                                                var cachedBodies = component.GetBodies3(0, out bodyInfo) as Array;
                                                var cachedModel = component.GetModelDoc2() as ModelDoc2;
                                                if (!component.IsSuppressed() && cachedBodies != null && cachedBodies.Length > 0)
                                                {
                                                    string recoveredPath = "";
                                                    if (cachedModel != null && cachedModel.GetType() == PartDocument)
                                                    {
                                                        string target = Path.Combine(models, Path.GetFileName(componentPath));
                                                        host.Application.ActivateDoc3(cachedModel.GetTitle(), false, 0, ref error);
                                                        int saveError = 0, saveWarning = 0;
                                                        if (cachedModel.Extension.SaveAs(target, SwApi.SaveCurrentVersion, SwApi.SaveSilent, null, ref saveError, ref saveWarning))
                                                        {
                                                            recoveredPath = target;
                                                            log("RECOVER cached model: " + target);
                                                        }
                                                        else
                                                        {
                                                            log("WARN cached model could not be saved: " + componentPath + "; error=" + saveError);
                                                        }

                                                        host.Application.ActivateDoc3(model.GetTitle(), false, 0, ref error);
                                                    }

                                                    foreach (var product in missingProducts.Where(product => Path.GetFileName(product.Path).Equals(Path.GetFileName(componentPath), StringComparison.OrdinalIgnoreCase)))
                                                    {
                                                        product.CachedGeometry = true;
                                                        product.RecoveredPath = recoveredPath;
                                                    }

                                                    log("KEEP cached missing component: " + component.Name2 + " | " + componentPath);
                                                    continue;
                                                }

                                                const int SuppressedComponent = 0;
                                                component.SetSuppression2(SuppressedComponent);
                                                log("SKIP missing component: " + component.Name2 + " | " + componentPath);
                                            }
                                        }
                                    }
                                }

                                job.Result = new DrawingEngine(host.Application, log, naming).Generate(model, templateDirectory, output, paper, exportPdf, missingProducts);
                                job.Status = "DONE";
                                job.Error = null;
                            }
                            catch (Exception ex)
                            {
                                job.Status = "FAILED";
                                job.Error = Volatile.Read(ref phase) == JobTimedOut ? "TIMEOUT after " + timeoutSeconds + " seconds" : ex.ToString();
                                log("FAIL " + job.Model + " | " + job.Error);
                            }
                            finally
                            {
                                Interlocked.CompareExchange(ref phase, JobFinished, JobActive);
                                job.ElapsedSeconds = clock.Elapsed.TotalSeconds;
                                Save(checkpoint, state);
                                if (ownedHost.Alive)
                                {
                                    log("STAGE closing owned documents");
                                    ownedHost.CloseOwnedDocuments(log);
                                }
                            }
                        }
                    }

                    job.ElapsedSeconds = clock.Elapsed.TotalSeconds;
                    log("TIMING " + job.Model + " | " + job.ElapsedSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " seconds");
                    reportJob(job);
                }
            }
            finally
            {
                if (host != null)
                {
                    host.Dispose();
                }

                foreach (var item in hashes)
                {
                    if (!File.Exists(item.Key))
                    {
                        log("SKIP source removed during generation: " + item.Key);
                        continue;
                    }

                    if (Hash(item.Key) != item.Value)
                    {
                        throw new InvalidOperationException("Source changed during generation: " + item.Key);
                    }
                }
            }

            Save(checkpoint, state);
            int done = selected.Count(item => item.Status == "DONE"), failed = selected.Count(item => item.Status == "FAILED"), skipped = selected.Count(item => item.Status == "SKIPPED");
            log("FINISHED drawings=" + done + "; failed=" + failed + "; skipped=" + skipped + "; automatic retries disabled");
            return failed > 0 ? 2 : 0;
        }
    }
}
