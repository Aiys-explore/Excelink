using System;
using System.IO;
using System.Threading;

namespace Excelink.Word
{
    internal static class DevSession
    {
        internal const string Message = "Excelink DEV 仅可使用开发测试目录内的本地副本。请从 Start-Dev.bat 启动。";

        // Kept alive by the connected DEV add-in, not by the launcher.
        internal static EventWaitHandle MarkActive()
        {
#if EXCELINK_RELEASE
            return null;
#else
            return new EventWaitHandle(true, EventResetMode.ManualReset, @"Local\ExcelinkDev.Active");
#endif
        }

        internal static bool CanActivate()
        {
#if EXCELINK_RELEASE
            return true;
#else
            // The launcher holds this event only while connecting its new Word process.
            string name = @"Local\ExcelinkDev.Start." + System.Diagnostics.Process.GetCurrentProcess().Id;
            EventWaitHandle gate;
            if (!EventWaitHandle.TryOpenExisting(name, out gate)) return false;
            using (gate) return gate.WaitOne(0);
#endif
        }

        internal static bool AcceptDocument(string path)
        {
#if EXCELINK_RELEASE
            return true;
#else
            string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                       "ExcelinkDev", "Workspaces");
            return IsTestFile(root, path);
#endif
        }

        internal static void RequireFile(string path)
        {
            if (!AcceptDocument(path)) throw new InvalidOperationException(Message);
        }

        internal static bool IsTestFile(string root, string path)
        {
            if (String.IsNullOrWhiteSpace(path) || path.Length < 4 || !Path.IsPathRooted(path) ||
                path[1] != ':' || (path[2] != '\\' && path[2] != '/') || path.IndexOf(':', 2) >= 0) return false;
            try
            {
                string full = Path.GetFullPath(path);
                string dir = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                if (!full.StartsWith(dir, StringComparison.OrdinalIgnoreCase) || !File.Exists(full)) return false;
                for (string current = full; current != null; current = Path.GetDirectoryName(current))
                    if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0) return false;
                return true;
            }
            catch (Exception e) when (e is IOException || e is UnauthorizedAccessException ||
                                       e is ArgumentException || e is NotSupportedException) { return false; }
        }
    }
}
