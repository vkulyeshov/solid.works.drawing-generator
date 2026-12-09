using System;
using System.IO;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class WorkingModelAccess
    {
        public static void RequireFileWriteAccess(string path)
        {
            try
            {
                using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite))
                {
                    // Probe access without changing the model or its attributes.
                }
            }
            catch (IOException error)
            {
                throw new IOException(BlockedMessage(path), error);
            }
            catch (UnauthorizedAccessException error)
            {
                throw new IOException(BlockedMessage(path), error);
            }
        }

        private static string BlockedMessage(string path)
        {
            return "Working model copy is locked or not writable: " + path
                + ". Close this output copy in the other application or restore write access, then retry the failed job. Source models were not changed.";
        }

        public static void RequireDocumentWriteAccess(ModelDoc2 model, string expectedPath, Action<string> log)
        {
            if (!string.Equals(Path.GetFullPath(model.GetPathName()), Path.GetFullPath(expectedPath), StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("SolidWorks opened a different model instead of the owned working copy: " + model.GetPathName());
            }
            if (!model.IsOpenedReadOnly())
            {
                return;
            }
            if (!model.SetReadOnlyState(false) || model.IsOpenedReadOnly())
            {
                throw new IOException(BlockedMessage(expectedPath));
            }
            log("MODEL restored write access to owned working copy: " + expectedPath);
        }
    }
}
