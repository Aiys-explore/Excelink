#if !EXCELINK_RELEASE
using System;
using System.Diagnostics;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Threading;

namespace Excelink.Word
{
    // Volatile, per-Word-session mailbox. No file names, URLs or commands cross it.
    internal static class DevUpdateSession
    {
        internal enum Stage { Missing, Ready, Requested, Downloading, Waiting, Cancelling, Failed }
        private const int State = 0, Major = 4, Minor = 8, Patch = 12, Cancel = 16, Size = 20;
        private static string Name(int pid) => @"Local\ExcelinkDev.Update.v1." + pid;

#if UPDATE_TOOL
        internal static void Watch(int pid)
        {
            using (var word = Process.GetProcessById(pid))
            {
                if (!String.Equals(word.ProcessName, "WINWORD", StringComparison.OrdinalIgnoreCase) ||
                    word.SessionId != Process.GetCurrentProcess().SessionId ||
                    !EventWaitHandle.TryOpenExisting(@"Local\ExcelinkDev.Start." + pid, out var gate)) return;
                using (gate) if (!gate.WaitOne(0)) return;
                using (var map = MemoryMappedFile.CreateNew(Name(pid), Size))
                using (var box = map.CreateViewAccessor())
                using (var ready = EventWaitHandle.OpenExisting(Name(pid) + ".Ready"))
                {
                    box.Write(State, (int)Stage.Ready);
                    ready.Set();
                    // Drain a pending click even if Word exits before the next poll.
                    while (true)
                    {
                        bool exited = word.WaitForExit(250);
                        if (box.ReadInt32(State) == (int)Stage.Requested)
                            Handle(word, box);
                        if (exited || word.HasExited) return;
                    }
                }
            }
        }

        private static void Handle(Process word, MemoryMappedViewAccessor box)
        {
            bool cancelled() => box.ReadInt32(Cancel) != 0 || !UpdateClient.Enabled;
            try
            {
                using (var pending = new EventWaitHandle(false, EventResetMode.ManualReset,
                    @"Local\ExcelinkDev.PaneUpdate"))
                using (var single = new Mutex(true, @"Local\ExcelinkDev.Updater", out bool first))
                {
                    if (!first) throw new InvalidDataException("请先关闭独立更新器，再重试。");
                    UpdateClient.Prepare();
                    Updater.ReadInstallation();
                    if (cancelled()) return;
                    var target = new Version(box.ReadInt32(Major),box.ReadInt32(Minor),box.ReadInt32(Patch));
                    box.Write(State, (int)Stage.Downloading);
                    var feed = UpdateClient.Feed;
                    var release = feed.CheckRequested(UpdateClient.Current, target);
                    if (cancelled()) return;
                    var data = feed.VerifiedDll(release, UpdateClient.Current);
                    if (cancelled()) return;
                    box.Write(State, (int)Stage.Waiting);
                    var until = DateTime.UtcNow.AddHours(24);
                    while (!word.WaitForExit(250))
                    {
                        if (cancelled()) return;
                        if (DateTime.UtcNow >= until) throw new InvalidDataException("等待测试 Word 退出超时，已取消。");
                    }
                    if (!cancelled()) Updater.Apply(target.ToString(), UpdateFeed.Hash(data), data);
                }
            }
            catch (Exception ex)
            {
                if (cancelled()) return;
                string reason = ex is InvalidDataException ? ex.Message :
                    "请检查网络或重新启动 DEV（" + ex.GetType().Name + "）。";
                try { UpdateClient.SaveHistory("升级未完成。" + reason); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                box.Write(State, (int)Stage.Failed);
                return;
            }
            finally
            {
                if (box.ReadInt32(State) != (int)Stage.Failed)
                    box.Write(State, (int)Stage.Ready);
            }
        }
#else
        private static readonly string Session = Name(Process.GetCurrentProcess().Id);

        // Only Word's UI thread posts requests. Publish State last, after the version.
        internal static Stage Access(Version request = null, bool cancel = false)
        {
            try
            {
                using (var map = MemoryMappedFile.OpenExisting(Session,MemoryMappedFileRights.ReadWrite))
                using (var box = map.CreateViewAccessor(0,Size))
                {
                    var stage = (Stage)box.ReadInt32(State);
                    if (stage == Stage.Ready || stage == Stage.Failed)
                    {
                        if (request == null || !UpdateClient.Enabled || request != UpdateClient.Available ||
                            request <= UpdateClient.Current || UpdateClient.Busy) return stage;
                        box.Write(Cancel,0);
                        box.Write(Major,request.Major);
                        box.Write(Minor,request.Minor);
                        box.Write(Patch,request.Build);
                        box.Write(State,(int)Stage.Requested);
                        return Stage.Requested;
                    }
                    if (cancel) box.Write(Cancel,1);
                    return box.ReadInt32(Cancel) != 0 ? Stage.Cancelling : stage;
                }
            }
            catch (IOException) { return Stage.Missing; }
            catch (UnauthorizedAccessException) { return Stage.Missing; }
            catch (System.Security.SecurityException) { return Stage.Missing; }
        }
#endif
    }
}
#endif
