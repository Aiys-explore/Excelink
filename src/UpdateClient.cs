using System;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace Excelink.Word
{
    internal static class UpdateClient
    {
#if EXCELINK_RELEASE
        internal static readonly UpdateFeed Feed = new UpdateFeed(false);
#else
        internal static readonly UpdateFeed Feed = new UpdateFeed(true);
#endif
        private static readonly Assembly Self = typeof(UpdateClient).Assembly;
        internal static Version Current = new Version(Self.GetName().Version.ToString(3));
        internal static readonly string Root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), Feed.Product);
        private static readonly string Data = Path.Combine(Root, "Updates");
        private static readonly string Disabled = Path.Combine(Data, "offline");
        private static readonly string LastCheck = Path.Combine(Data, "checked.txt");
        internal static volatile bool Cancel;
        internal static volatile bool Finished = false;
        private static readonly string History = Path.Combine(Data, "last.txt");
        private static readonly object Sync = new object();
        private static volatile UpdateRelease release;
        private static DateTime nextCheck;
        internal static volatile bool Busy;
        internal static volatile string Status = "";
        internal static bool Enabled => !File.Exists(Disabled);
#if UPDATE_TOOL || EXCELINK_RELEASE
        internal static void SaveHistory(string text) { File.WriteAllText(History,text); }
#endif
        internal static Version Available => Feed.VersionOf(release) ?? cachedVersion;
        private static volatile Version cachedVersion;

        internal static void CheckPath(string path)
        {
            if ((File.Exists(path) || Directory.Exists(path)) &&
                (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
                throw new IOException("更新路径不能是重解析点。");
        }

        internal static void Prepare()
        {
            foreach (string p in new[] { Root, Data, History, Disabled, LastCheck }) CheckPath(p);
            Directory.CreateDirectory(Data);
        }

        internal static void SetEnabled(bool enabled)
        {
            Prepare();
            if (enabled) File.Delete(Disabled);
            else File.WriteAllText(Disabled, "offline");
            release = null;
            cachedVersion = null;
            Status = enabled ? "已允许检查更新。" : "已关闭联网检查，仍可使用离线安装包。";
        }

        internal static string LastResult()
        {
            try { return File.Exists(History) ? File.ReadAllText(History) : ""; }
            catch (IOException) { return ""; }
            catch (UnauthorizedAccessException) { return ""; }
        }

#if UPDATE_TOOL || EXCELINK_RELEASE
        internal static bool Previous(out string version, out string hash)
        {
            version = hash = null;
#if UPDATE_TOOL
            string dll = Updater.CurrentFile;
#else
            string dll = Self.Location;
#endif
            string file = Path.Combine(Path.GetDirectoryName(dll), "previous.txt");
            if (!File.Exists(file)) return false;
            CheckPath(file);
            Match record = Regex.Match(File.ReadAllText(file), @"\A(\d+\.\d+\.\d+) ([A-F0-9]{64})\z");
            Version v;
            if (!record.Success || !Version.TryParse(record.Groups[1].Value, out v) || v >= Current) return false;
            version = v.ToString();
            hash = record.Groups[2].Value;
            return true;
        }

        internal static string RollbackVersion()
        {
            try { return Previous(out string v, out _) ? v : null; }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
        }

#endif
        private static void Run(string message, Action operation)
        {
            lock (Sync)
            {
                if (Busy || Finished) return;
                Cancel = false;
                Busy = true;
                Status = message;
            }
            Task.Run(() => {
                try { Prepare(); operation(); }
                catch (OperationCanceledException) { Status = "连接 GitHub 超时，请稍后重试。"; }
                catch (System.Net.Http.HttpRequestException) { Status = "无法连接 GitHub，请检查网络或稍后重试。"; }
                catch (InvalidDataException e) { Status = e.Message; }
                catch (Exception e) { Status = "未完成更新。请稍后重试或使用离线包（" + e.GetType().Name + "）。"; }
                finally { Busy = false; }
            });
        }

        internal static void Check(bool automatic)
        {
            if (automatic && DateTime.UtcNow < nextCheck) return;
            nextCheck = DateTime.UtcNow.AddHours(1);
            if (!Enabled) return;
            Run("正在检查 GitHub…", () => {
                if (!Enabled) return;
                if (automatic && File.Exists(LastCheck) && File.GetLastWriteTimeUtc(LastCheck) > DateTime.UtcNow.AddDays(-1)
                    && File.GetLastWriteTimeUtc(LastCheck) <= DateTime.UtcNow)
                {
                    // Cache only the version for the notice. Fetch fresh metadata before download.
                    Version cached;
                    if (Version.TryParse(File.ReadAllText(LastCheck), out cached) && cached > Current)
                    {
                        cachedVersion = cached;
                        Status = "有新版本 " + cached + "。";
                    }
                    else Status = "最近 24 小时已检查。";
                    return;
                }
                release = null;
                cachedVersion = null;
                var found = Feed.Check(Current);
                if (!Enabled) return;
                var target = Feed.VersionOf(found);
                release = found;
                File.WriteAllText(LastCheck, (target ?? Current).ToString());
                Status = found == null ? "当前通道没有更高版本。" : "可更新到 " + target + "。";
            });
        }

#if UPDATE_TOOL
        internal static void Schedule(bool rollback)
        {
            var selected = release;
            if (!rollback && (!Enabled || selected == null)) return;
            Run(rollback ? "正在准备回退…" : "正在下载并校验…", () => {
                string version, hash;
                byte[] bytes = null;
                if (rollback)
                {
                    if (!Previous(out version, out hash)) throw new InvalidDataException("无有效回退记录。");
                }
                else
                {
                    version = Feed.VersionOf(selected).ToString();
                    if (!Enabled) throw new InvalidDataException("联网已关闭。");
                    bytes = Feed.VerifiedDll(selected, Current);
                    hash = UpdateFeed.Hash(bytes);
                }
                Updater.Apply(version, hash, bytes);
            });
        }

#endif
    }
}
