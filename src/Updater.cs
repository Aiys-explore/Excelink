using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace Excelink.Word
{
    // Reuse identity checks and transactional COM registration in both channels.
    internal static class Updater
    {
#if UPDATE_TOOL
        private const int SetupTimeout = 5000;
#else
        private const int SetupTimeout = 100;
#endif
        private static RegistryView view;
        private static readonly string[] Classes = { ComIdentity.ConnectClsid, ComIdentity.TaskPaneClsid };
        private static string Key(string id) => @"Software\Classes\CLSID\{" + id + @"}\InprocServer32";
        private static string Product => UpdateClient.Feed.Product;
        private static string Installed(Version v, string hash) =>
            Path.Combine(UpdateClient.Root, "v" + v + "-" + hash.Substring(0,12), Product + ".dll");
        private static string Identity(Version v) => Product + ", Version=" + v + ".0, Culture=neutral, PublicKeyToken=null";
        internal static string CurrentFile { get; private set; }
        private static string currentHash;

#if UPDATE_TOOL
        [STAThread]
        private static void Main(string[] args)
        {
            if (args.Length != 0)
            {
#if !EXCELINK_RELEASE
                if (args.Length == 2 && args[0] == "--session" && int.TryParse(args[1], out int pid) && pid > 0)
                {
                    try { DevUpdateSession.Watch(pid); }
                    catch (Exception) { /* Launcher checks readiness. Never block Word on a worker dialog. */ }
                }
#endif
                return;
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try
            {
                using (var single = new Mutex(true, @"Local\" + Product + ".Updater", out bool first))
                {
                    if (!first) throw new InvalidDataException("本通道更新器已打开。");
                    UpdateClient.Prepare();
                    ReadInstallation();
                    using (var dialog = new UpdateDialog()) Application.Run(dialog);
                }
            }
            catch (Exception e) { MessageBox.Show(e.Message, ComIdentity.Title + " · 更新器"); }
        }

#endif
        internal static void ReadInstallation()
        {
            foreach (var arch in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            using (var hk = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, arch))
            using (var key = hk.OpenSubKey(Key(Classes[0])))
            {
                if (key == null) continue;
                var file = key.GetValue("CodeBase") as string;
                if (String.IsNullOrEmpty(file) || !file.StartsWith(UpdateClient.Root + "\\", StringComparison.OrdinalIgnoreCase) ||
                    !String.Equals(Path.GetFullPath(file),file,StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("当前安装路径无效。");
                UpdateClient.CheckPath(Path.GetDirectoryName(file));
                UpdateClient.CheckPath(file);
                currentHash = UpdateFeed.Hash(File.ReadAllBytes(file));
                var v = Version.Parse(AssemblyName.GetAssemblyName(file).Version.ToString(3));
                if (!String.Equals(file, Installed(v,currentHash),StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("当前 DLL 与安装目录不匹配。");
                Validate(file,v,currentHash);
                view = arch;
                CurrentFile = file;
#if UPDATE_TOOL
                UpdateClient.Current = v;
#else
                if (v != UpdateClient.Current || !String.Equals(typeof(Updater).Assembly.Location, file, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("安装已变化，请重启 Word。");
#endif
                AssertRegistration(hk);
                return;
            }
            throw new InvalidDataException("请先安装该通道的 Excelink。");
        }

        private static void AssertRegistration(RegistryKey hk)
        {
            foreach (string id in Classes)
            using (var k = hk.OpenSubKey(Key(id)))
                if (k == null || !Equals(k.GetValue("CodeBase"), CurrentFile) ||
                    !Equals(k.GetValue("Assembly"), Identity(UpdateClient.Current)))
                    throw new InvalidDataException("注册状态已变化，请重新检查安装。");
        }

        private static void Validate(string path, Version target, string hash)
        {
            UpdateClient.CheckPath(Path.GetDirectoryName(path));
            UpdateClient.CheckPath(path);
            if (UpdateFeed.Hash(File.ReadAllBytes(path)) != hash ||
                AssemblyName.GetAssemblyName(path).FullName != Identity(target))
                throw new InvalidDataException("程序版本、通道或 SHA-256 不符。");
        }

        private static bool Running()
        {
#if EXCELINK_RELEASE
            using (var self = Process.GetCurrentProcess())
            {
                bool found = false;
                foreach (var process in Process.GetProcessesByName("WINWORD"))
                    using (process)
                        try
                        {
                            if (process.Id == self.Id || process.SessionId != self.SessionId) continue;
#if !UPDATE_TOOL
                            if (ReleaseSession.Closing(process.Id)) continue;
#endif
                            found = true;
                        }
                        catch (InvalidOperationException) { }
                return found;
            }
#else
            if (EventWaitHandle.TryOpenExisting(@"Local\ExcelinkDev.Active", out var active))
            {
                active.Dispose();
                return true;
            }
            try { using (File.Open(CurrentFile,FileMode.Open,FileAccess.Read,FileShare.None)) return false; }
            catch (IOException) { return true; }
#endif
        }

        private static void StageFile(Version target, string hash, byte[] data)
        {
            string dest = Installed(target,hash);
            bool back = data == null;
            if (!back)
            {
                string dir = Path.GetDirectoryName(dest);
                UpdateClient.CheckPath(dir);
                Directory.CreateDirectory(dir);
                UpdateClient.CheckPath(dest);
                if (!File.Exists(dest))
                {
                    string temp = Path.Combine(dir, Guid.NewGuid().ToString("N") + ".dll");
                    try
                    {
                        File.WriteAllBytes(temp,data);
                        Validate(temp,target,hash);
                        File.Move(temp,dest);
                    }
                    finally { if (File.Exists(temp)) File.Delete(temp); }
                }
            }
            Validate(dest,target,hash);
        }

#if EXCELINK_RELEASE && !UPDATE_TOOL
        internal static void PrepareSwitch(Version target, string hash, byte[] data)
        {
            ReadInstallation();
            StageFile(target,hash,data);
        }

        internal static void CommitSwitch(Version target, string hash, bool back)
        {
            ReadInstallation();
            if (back && (!UpdateClient.Previous(out var v,out var digest) || v != target.ToString() || digest != hash))
                throw new InvalidDataException("回退记录已改变。");
            if (Running()) return;
#else
        internal static void Apply(string number, string hash, byte[] data)
        {
            var target = Version.Parse(number);
            bool back = data == null;
#endif
            if (back ? target >= UpdateClient.Current : target <= UpdateClient.Current)
                throw new InvalidDataException("更新方向或版本不符。");
            var dest = Installed(target,hash);
#if UPDATE_TOOL
            UpdateClient.Status = "已校验。请保存并关闭对应 Word 窗口，保留此更新器。";
            var until = DateTime.UtcNow.AddHours(24);
            while (Running())
            {
                if (DateTime.UtcNow >= until) throw new InvalidDataException("等待超时，已取消。");
                if (UpdateClient.Cancel) throw new InvalidDataException("操作已取消。");
                Thread.Sleep(400);
            }
#endif
            using (var mutex = new Mutex(false, @"Local\" + Product + ".Setup"))
            {
                try { if (!mutex.WaitOne(SetupTimeout)) throw new InvalidDataException("安装器正在使用，请稍后再试。"); }
                catch (AbandonedMutexException) { }
                try
                {
                    using (var hk = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view))
                    {
                        UpdateClient.Prepare();
                        AssertRegistration(hk);
                        Validate(CurrentFile,UpdateClient.Current,currentHash);
#if UPDATE_TOOL
                        StageFile(target,hash,data);
#else
                        Validate(dest,target,hash);
#endif
                        if (!back)
                        {
                            string record = Path.Combine(Path.GetDirectoryName(dest),"previous.txt");
                            UpdateClient.CheckPath(record);
                            File.WriteAllText(record,UpdateClient.Current + " " + currentHash);
                        }
                        AssertRegistration(hk);
                        if (Running() || UpdateClient.Cancel) throw new InvalidDataException("已取消或 Word 已重开，请重试。");
                        UpdateClient.Status = "正在切换版本…";
                        Switch(hk,target,dest);
                        UpdateClient.Finished = true;
                        UpdateClient.Status = "已切换到 " + target + "。请重新打开 Word。";
                    }
                }
                finally { mutex.ReleaseMutex(); }
            }
        }

        private static void Switch(RegistryKey hk, Version target, string dest)
        {
            var undo = new Stack<Action>();
            try
            {
                foreach (string id in Classes)
                using (var key = hk.OpenSubKey(Key(id),true))
                {
                    foreach (string name in new[] { "Assembly", "CodeBase" })
                    {
                        string old = name == "Assembly" ? Identity(UpdateClient.Current) : CurrentFile;
                        string next = name == "Assembly" ? Identity(target) : dest;
                        if (!Equals(key.GetValue(name),old)) throw new InvalidDataException("注册项已变化。");
                        key.SetValue(name,next,RegistryValueKind.String);
                        undo.Push(() => {
                            using (var previous = hk.OpenSubKey(Key(id),true))
                                if (Equals(previous.GetValue(name),next)) previous.SetValue(name,old,RegistryValueKind.String);
                        });
                        if (!Equals(key.GetValue(name),next)) throw new IOException("注册校验失败。");
                    }
                }
                UpdateClient.SaveHistory("已从 " + UpdateClient.Current + " 切换到 " + target + "。");
            }
            catch
            {
                Exception error = null;
                foreach (var restore in undo)
                    try { restore(); }
                    catch (Exception e) { error = e; }
                if (error != null) throw new InvalidDataException("注册恢复未完成，请使用原安装包检查。",error);
                throw;
            }
        }
    }
}
