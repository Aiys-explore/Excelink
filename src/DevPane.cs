#if !EXCELINK_RELEASE
using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;

namespace Excelink.Word
{
    // Word can create the stable pane after the DEV pane on DocumentChange.
    // Work only on the UI thread of the launcher-authorized DEV instance.
    internal sealed class DevPane : IDisposable
    {
        private readonly Timer retry = new Timer { Interval = 100 };
        private int remaining;
        private bool launched;
        private IntPtr window;
        private readonly dynamic word;
        private static readonly Guid StableControl = new Guid("05D3806F-79B7-4DBE-BD13-B63855F0C063");
        private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;

        internal DevPane(object application)
        {
            word = application;
            retry.Tick += (sender, args) => Check();
        }

        internal void OnPaneReady(int hwnd)
        {
            window = new IntPtr(hwnd);
            remaining = 70; // Bound retries below the launcher's eight-second timeout.
            retry.Start();
            Check();
        }

        public void Dispose() => retry.Dispose();

        private bool StableConnected()
        {
            foreach (dynamic addin in word.COMAddIns)
                if (String.Equals((string)addin.ProgId, "Excelink.Word.Connect", StringComparison.OrdinalIgnoreCase))
                    return (bool)addin.Connect;
            return false;
        }

        private void Complete()
        {
            retry.Stop();
            if (launched) return;
            launched = true;
            if (System.Threading.EventWaitHandle.TryOpenExisting(
                @"Local\ExcelinkDev.Ready." + GetCurrentProcessId(), out var ready))
                using (ready) ready.Set();
        }

        private void Check()
        {
            if (--remaining <= 0) retry.Stop();
            try
            {
                if (window == IntPtr.Zero || GetWindowThreadProcessId(window, out uint pid) == 0 ||
                    pid != GetCurrentProcessId() || word.Documents.Count == 0 ||
                    word.ActiveProtectedViewWindow != null || window != new IntPtr((int)word.ActiveWindow.Hwnd) ||
                    !DevSession.AcceptDocument((string)word.ActiveDocument.FullName))
                {
                    retry.Stop();
                    return;
                }
                if (!StableConnected()) { Complete(); return; }

                Control stable = null;
                EnumChildWindows(window, (handle, _) =>
                {
                    var control = Control.FromHandle(handle);
                    if (control == null || control.IsDisposed || control.InvokeRequired) return true;
                    var type = control.GetType();
                    if (type.FullName != "Excelink.Word.TaskPaneControl" ||
                        type.Assembly.GetName().Name != "Excelink" || type.GUID != StableControl) return true;
                    stable = control;
                    return false;
                }, IntPtr.Zero);
                if (stable == null) return;

                // Frozen 1.1.0 exposes no public visibility command. Resolve its exact
                // pane from its own WinForms control. Never disconnect either add-in.
                object host = stable.GetType().GetProperty("Host", Instance)?.GetValue(stable);
                var pane = host?.GetType().GetField("_taskPane", Instance)?.GetValue(host) as Office.CustomTaskPane;
                if (pane == null || !ReferenceEquals(pane.ContentControl, stable)) return;
                if (pane.Visible) pane.Visible = false;
                if (!pane.Visible) Complete();
            }
            catch (COMException) { /* Word is still switching windows. */ }
            catch (InvalidComObjectException) { }
            catch (InvalidOperationException) { }
            catch (TargetInvocationException) { }
        }

        private delegate bool EnumWindow(IntPtr hwnd, IntPtr state);
        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr parent, EnumWindow callback, IntPtr state);
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentProcessId();
    }
}
#endif
