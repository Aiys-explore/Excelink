using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net.Http;
using System.Security.Authentication;
using System.Threading;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace Excelink.Word
{
    [DataContract]
    internal sealed class ReleaseAsset
    {
        [DataMember(Name="name", IsRequired=true)] internal string Name { get; set; }
        [DataMember(Name="digest")] internal string Digest { get; set; }
        [DataMember(Name="size", IsRequired=true)] internal long Size { get; set; }
    }

    [DataContract]
    internal sealed class UpdateRelease
    {
        [DataMember(Name="tag_name", IsRequired=true)] internal string Tag { get; set; }
        [DataMember(Name="prerelease", IsRequired=true)] internal bool Preview { get; set; }
        [DataMember(Name="draft", IsRequired=true)] internal bool Draft { get; set; }
        [DataMember(Name="assets", IsRequired=true)] internal ReleaseAsset[] Assets { get; set; }
    }

    internal sealed class UpdateFeed
    {
        const string Repo = "Aiys-explore/Excelink";
        const int MaxZip = 32 * 1024 * 1024, MaxDll = 12 * 1024 * 1024;
        private readonly bool dev;
        private readonly Func<string,int,byte[]> fetch;
        internal string Product => dev ? "ExcelinkDev" : "Excelink";
        internal string Endpoint => "https://api.github.com/repos/" + Repo +
            (dev ? "/releases?per_page=30" : "/releases/latest");

        internal UpdateFeed(bool dev, Func<string,int,byte[]> fetch = null)
        {
            this.dev = dev;
            this.fetch = fetch ?? Download;
        }

        internal static string Hash(byte[] bytes)
        {
            using (var sha = SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "");
        }

        internal static bool Trusted(Uri uri)
        {
            return uri.IsAbsoluteUri && uri.Scheme == "https" && uri.IsDefaultPort &&
                uri.UserInfo == "" && new[] { "api.github.com", "github.com",
                    "release-assets.githubusercontent.com", "objects.githubusercontent.com" }.Contains(uri.IdnHost);
        }

        internal static byte[] ReadLimited(Stream stream, int limit)
        {
            using (var result = new MemoryStream())
            {
                byte[] buffer = new byte[32768];
                int n;
                while ((n = stream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    if (result.Length + n > limit) throw new InvalidDataException("更新文件超过大小限制。");
                    result.Write(buffer, 0, n);
                }
                return result.ToArray();
            }
        }

        private static byte[] Download(string url, int limit)
        {
            var uri = new Uri(url);
            // Word may host the CLR with legacy TLS defaults. Keep the protocol
            // local to this client so other add-ins retain their own settings.
            using (var handler = new HttpClientHandler {
                AllowAutoRedirect = false, UseCookies = false, UseDefaultCredentials = false,
                SslProtocols = SslProtocols.Tls12
            })
            using (var client = new HttpClient(handler))
            using (var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30)))
            {
                client.DefaultRequestHeaders.UserAgent.ParseAdd("Excelink-Updater");
                client.DefaultRequestHeaders.CacheControl = new System.Net.Http.Headers.CacheControlHeaderValue {
                    NoCache = true, NoStore = true
                };
                for (int i = 0; i < 4; ++i)
                {
                    if (!Trusted(uri)) throw new InvalidDataException("更新地址不受信任。");
                    using (var response = client.GetAsync(uri, HttpCompletionOption.ResponseHeadersRead,
                        timeout.Token).GetAwaiter().GetResult())
                    {
                        int code = (int)response.StatusCode;
                        if (code >= 300 && code < 400 && response.Headers.Location != null)
                        {
                            uri = new Uri(uri, response.Headers.Location);
                            continue;
                        }
                        if (code != 200) throw new InvalidDataException("GitHub 返回 HTTP " + code + "，请稍后再试。");
                        if (response.Content.Headers.ContentLength > limit) throw new InvalidDataException("更新文件超过大小限制。");
                        using (timeout.Token.Register(response.Dispose))
                        using (var stream = response.Content.ReadAsStreamAsync().GetAwaiter().GetResult())
                            return ReadLimited(stream, limit);
                    }
                }
            }
            throw new InvalidDataException("更新地址重定向过多。");
        }

        internal Version VersionOf(UpdateRelease release)
        {
            if (release == null || release.Draft || release.Preview != dev || release.Tag == null) return null;
            string prefix = dev ? "dev-v" : "v";
            if (!release.Tag.StartsWith(prefix, StringComparison.Ordinal)) return null;
            string number = release.Tag.Substring(prefix.Length);
            Version v;
            if (!Version.TryParse(number, out v) || v.Revision >= 0 || v.Build < 0 ||
                v.ToString() != number || v.Major > 65534 || v.Minor > 65534 || v.Build > 65534) return null;
            return v;
        }

        internal UpdateRelease Check(Version current)
        {
            using (var stream = new MemoryStream(fetch(Endpoint, 4 * 1024 * 1024)))
            {
                var releases = dev ? (UpdateRelease[])new DataContractJsonSerializer(typeof(UpdateRelease[])).ReadObject(stream)
                    : new[] { (UpdateRelease)new DataContractJsonSerializer(typeof(UpdateRelease)).ReadObject(stream) };
                return releases.Where(x => VersionOf(x) > current).OrderByDescending(VersionOf).FirstOrDefault();
            }
        }

        // The pane may have displayed a cached version. Never substitute a newer
        // release that appeared between the click and the worker's fresh request.
        internal UpdateRelease CheckRequested(Version current, Version requested)
        {
            if (!dev || requested == null || requested <= current)
                throw new InvalidDataException("开发版更新目标无效。");
            var release = Check(current);
            if (VersionOf(release) != requested)
                throw new InvalidDataException("可用版本已变化，请重新检查更新。");
            return release;
        }

        private byte[] Get(UpdateRelease release, string name, int limit)
        {
            var assets = release.Assets.Where(a => a.Name == name).ToArray();
            if (assets.Length != 1 || assets[0].Size <= 0 || assets[0].Size > limit)
                throw new InvalidDataException("发布附件缺失、重复或大小异常。");
            string url = "https://github.com/" + Repo + "/releases/download/" + release.Tag + "/" + name;
            var data = fetch(url, limit);
            if (data.LongLength != assets[0].Size ||
                !String.Equals("sha256:" + Hash(data), assets[0].Digest, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("GitHub 附件 SHA-256 校验失败。");
            return data;
        }

        internal byte[] VerifiedDll(UpdateRelease release, Version current)
        {
            var target = VersionOf(release);
            if (target == null || target <= current) throw new InvalidDataException("更新通道或版本不匹配。");
            string archive = Product + "-v" + target + "-Windows.zip";
            var sums = Encoding.UTF8.GetString(Get(release, "SHA256SUMS.txt", 65536)).TrimStart('\uFEFF');
            var lines = sums.Split('\n').Select(x => Regex.Match(x.Trim(), @"^([0-9a-fA-F]{64})\s+\*?(.+)$"))
                .Where(m => m.Success && m.Groups[2].Value == archive).ToArray();
            if (lines.Length != 1) throw new InvalidDataException("校验清单中没有唯一匹配的安装包。");
            byte[] bytes = Get(release, archive, MaxZip);
            if (!String.Equals(Hash(bytes), lines[0].Groups[1].Value, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("安装包与 SHA256SUMS.txt 不一致。");
            // No extraction paths or executable scripts from the remote package are used.
            using (var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read))
            {
                var entries = zip.Entries.Where(e => e.FullName.Replace('\\','/') == Product + "/bin/" + Product + ".dll").ToArray();
                if (entries.Length != 1 || entries[0].Length <= 0 || entries[0].Length > MaxDll)
                    throw new InvalidDataException("安装包中的 DLL 不匹配。");
                using (var stream = entries[0].Open()) return ReadLimited(stream, MaxDll);
            }
        }
    }
}
