#if EXCELINK_RELEASE && !UPDATE_TOOL
using System;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Threading;
using System.Threading.Tasks;

namespace Excelink.Word
{
    // Keep the approved version in this user's live Word processes only. The last
    // normal disconnect can commit it. A crash cannot leave a job on disk.
    internal static class ReleaseSession
    {
        internal enum Stage { Missing, Ready, Downloading, Waiting, Failed, Rollback, RollingBack }
        const string Name = @"Local\Excelink.Word.Update.v2";
        const int State = 0, Serial = 4, Major = 8, Minor = 12, Patch = 16, Digest = 20;
        // Word processes can overlap briefly during a simultaneous shutdown.
        // Keep the marker alive until the host exits, not just until this callback ends.
        private static EventWaitHandle exiting;
        internal static bool Closing(int pid)
        {
            if (!EventWaitHandle.TryOpenExisting(Name + ".Closing." + pid,out var handle)) return false;
            using (handle) return handle.WaitOne(0);
        }

        private static MemoryMappedFile map;
        private static MemoryMappedViewAccessor box;
        private static readonly object Sync = new object();

        internal static void Start()
        {
            try
            {
                lock (Sync)
                {
                    if (box != null) return;
                    exiting?.Dispose();
                    exiting = null;
                    map = MemoryMappedFile.CreateOrOpen(Name, Digest + 32);
                    box = map.CreateViewAccessor();
                }
            }
            catch (Exception) { /* Restricted environments retain all document features. */ }
        }

        private static Stage Locked(Func<Stage,Stage> action, int timeout)
        {
            lock (Sync)
            {
                if (box == null) return Stage.Missing;
                using (var gate = new Mutex(false,Name + ".Lock"))
                {
                    try { if (!gate.WaitOne(timeout)) return Stage.Missing; }
                    catch (AbandonedMutexException) { }
                    try
                    {
                        var current = (Stage)box.ReadInt32(State);
                        var next = action(current == Stage.Missing ? Stage.Ready : current);
                        if (current != next) box.Write(State,(int)next);
                        return next;
                    }
                    finally { gate.ReleaseMutex(); }
                }
            }
        }

        internal static Stage Access(Version target = null, bool cancel = false, bool back = false)
        {
            try
            {
                return Locked(stage => {
                    if (cancel)
                    {
                        box.Write(Serial,box.ReadInt32(Serial) + 1);
                        return Stage.Ready;
                    }
                    if (target == null || UpdateClient.Busy ||
                        (stage != Stage.Ready && stage != Stage.Failed)) return stage;
                    if (back ? target.ToString() != UpdateClient.RollbackVersion() :
                        !UpdateClient.Enabled || target != UpdateClient.Available || target <= UpdateClient.Current)
                        return stage;
                    int serial = box.ReadInt32(Serial) + 1;
                    box.Write(Serial,serial);
                    Task.Run(() => Prepare(serial,target,back));
                    return back ? Stage.Rollback : Stage.Downloading;
                },target == null && !cancel ? 0 : 100);
            }
            catch (Exception) { return Stage.Missing; }
        }

        private static void Prepare(int serial, Version target, bool back)
        {
            try
            {
                UpdateClient.Prepare();
                byte[] data = null;
                string hash;
                if (back)
                {
                    if (!UpdateClient.Previous(out var v,out hash) || v != target.ToString())
                        throw new InvalidDataException("回退记录已变化。");
                }
                else
                {
                    var feed = UpdateClient.Feed;
                    var release = feed.CheckRequested(UpdateClient.Current,target);
                    if (!Active(serial)) return;
                    data = feed.VerifiedDll(release,UpdateClient.Current);
                    hash = UpdateFeed.Hash(data);
                }
                if (!Active(serial)) return;
                Updater.PrepareSwitch(target,hash,data);
                Locked(stage => {
                    if (serial != box.ReadInt32(Serial)) return stage;
                    if (!back && !UpdateClient.Enabled) return Stage.Ready;
                    box.Write(Major,target.Major);
                    box.Write(Minor,target.Minor);
                    box.Write(Patch,target.Build);
                    for (int i=0;i<32;i++) box.Write(Digest+i,Convert.ToByte(hash.Substring(i*2,2),16));
                    return back ? Stage.RollingBack : Stage.Waiting;
                },1000);
            }
            catch (Exception e)
            {
                try
                {
                    Locked(stage => {
                        if (serial != box.ReadInt32(Serial)) return stage;
                        SaveFailure(e);
                        return Stage.Failed;
                    },1000);
                }
                catch (Exception) { }
            }
        }

        private static bool Active(int serial)
        {
            bool active = false;
            Locked(stage => {
                active = box.ReadInt32(Serial) == serial;
                if (active && stage == Stage.Downloading && !UpdateClient.Enabled)
                {
                    active = false;
                    return Stage.Ready;
                }
                return stage;
            },1000);
            return active;
        }

        private static void SaveFailure(Exception e)
        {
            try
            {
                UpdateClient.SaveHistory("未完成。" + (e is InvalidDataException ? e.Message :
                    "请检查网络或使用 IT 认可的安装包。" + e.GetType().Name));
            }
            catch (Exception) { }
        }

        internal static void Stop(bool shutdown)
        {
            try
            {
                if (!shutdown) return;
                Locked(stage => {
                    if (stage != Stage.Waiting && stage != Stage.RollingBack) return stage;
                    using (var host = System.Diagnostics.Process.GetCurrentProcess())
                        exiting = new EventWaitHandle(true, EventResetMode.ManualReset,Name + ".Closing." + host.Id);
                    if (stage == Stage.Waiting && !UpdateClient.Enabled) return Stage.Ready;
                    var target = new Version(box.ReadInt32(Major),box.ReadInt32(Minor),box.ReadInt32(Patch));
                    byte[] digest = new byte[32];
                    box.ReadArray(Digest,digest,0,digest.Length);
                    Updater.CommitSwitch(target,BitConverter.ToString(digest).Replace("-",""),stage == Stage.RollingBack);
                    return UpdateClient.Finished ? Stage.Ready : stage;
                },100);
            }
            catch (Exception e) { SaveFailure(e); }
            finally
            {
                lock (Sync)
                {
                    box?.Dispose();
                    box = null;
                    map?.Dispose();
                    map = null;
                }
            }
        }
    }
}
#endif
