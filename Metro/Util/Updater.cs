using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace Metro
{
    public class ReleaseInfo
    {
        public string Tag = "";
        public string Notes = "";
        public string Url = "";
        public string Sha256 = "";
        public long Size = 0;

        public bool HasAsset
        {
            get { return !string.IsNullOrEmpty(Url); }
        }
    }

    public static class Updater
    {
        const string Owner = "gemilepus";
        const string Repo = "Scriptboxie";
        const string AssetName = "Scriptboxie.Portable.x64.zip";
        const string ExeName = "Scriptboxie.exe";
        public const string AssetMissingMessage = "Scriptboxie.Portable.x64.zip is missing from the latest release";

        public const string StagingFolder = "_update";
        const string StagedZipName = "update.zip";
        const string StagedExeName = "Scriptboxie.new.exe";
        const string BackupExeName = "Scriptboxie.old.exe";

        static readonly HttpClient Http = new HttpClient { Timeout = Timeout.InfiniteTimeSpan };

        static Updater()
        {
            Http.DefaultRequestHeaders.UserAgent.ParseAdd("Scriptboxie");
        }

        #region paths and version

        public static string ExePath
        {
            get { return Environment.ProcessPath; }
        }

        public static string InstallDir
        {
            get { return Path.GetDirectoryName(Environment.ProcessPath); }
        }

        public static string StagingDir
        {
            get { return Path.Combine(InstallDir, StagingFolder); }
        }

        public static string StagedZip
        {
            get { return Path.Combine(StagingDir, StagedZipName); }
        }

        public static string StagedExe
        {
            get { return Path.Combine(StagingDir, StagedExeName); }
        }

        public static string BackupExe
        {
            get { return Path.Combine(InstallDir, BackupExeName); }
        }

        public static Version CurrentVersion()
        {
            try
            {
                Version parsed;
                if (Version.TryParse(FileVersionInfo.GetVersionInfo(ExePath).FileVersion, out parsed))
                {
                    return parsed;
                }
            }
            catch
            {
            }
            return new Version(0, 0);
        }

        public static Version TagVersion(string tag)
        {
            Version parsed;
            if (Version.TryParse((tag ?? "").Trim().TrimStart('v', 'V'), out parsed))
            {
                return parsed;
            }
            return new Version(0, 0);
        }

        public static bool IsNewer(ReleaseInfo release)
        {
            if (release == null || string.IsNullOrEmpty(release.Tag))
            {
                return false;
            }
            return TagVersion(release.Tag) != CurrentVersion();
        }

        #endregion

        #region release api / download

        public static async Task<ReleaseInfo> GetLatestAsync(CancellationToken ct)
        {
            ReleaseInfo info = new ReleaseInfo();

            using (HttpRequestMessage req = new HttpRequestMessage(HttpMethod.Get,
                "https://api.github.com/repos/" + Owner + "/" + Repo + "/releases/latest"))
            {
                req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.github+json"));

                using (HttpResponseMessage resp = await Http.SendAsync(req, ct).ConfigureAwait(false))
                {
                    resp.EnsureSuccessStatusCode();
                    string json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);

                    using (JsonDocument doc = JsonDocument.Parse(json))
                    {
                        JsonElement root = doc.RootElement;
                        info.Tag = JsonString(root, "tag_name");
                        info.Notes = JsonString(root, "body");

                        JsonElement assets;
                        if (root.TryGetProperty("assets", out assets) && assets.ValueKind == JsonValueKind.Array)
                        {
                            foreach (JsonElement asset in assets.EnumerateArray())
                            {
                                if (!JsonString(asset, "name").Equals(AssetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    continue;
                                }

                                info.Url = JsonString(asset, "browser_download_url");
                                info.Sha256 = JsonString(asset, "digest").Replace("sha256:", "", StringComparison.OrdinalIgnoreCase);

                                JsonElement size;
                                if (asset.TryGetProperty("size", out size) && size.ValueKind == JsonValueKind.Number)
                                {
                                    info.Size = size.GetInt64();
                                }
                                break;
                            }
                        }
                    }
                }
            }

            return info;
        }

        static string JsonString(JsonElement element, string name)
        {
            JsonElement value;
            if (element.TryGetProperty(name, out value) && value.ValueKind == JsonValueKind.String)
            {
                return value.GetString() ?? "";
            }
            return "";
        }

        public static async Task DownloadAsync(ReleaseInfo release, string destPath, IProgress<long> progress, CancellationToken ct)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(destPath));

            using (HttpResponseMessage resp = await Http.GetAsync(release.Url, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false))
            {
                resp.EnsureSuccessStatusCode();

                using (Stream src = await resp.Content.ReadAsStreamAsync().ConfigureAwait(false))
                using (FileStream dst = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 16))
                {
                    byte[] buffer = new byte[1 << 16];
                    long done = 0;
                    int read;

                    while ((read = await src.ReadAsync(buffer, 0, buffer.Length, ct).ConfigureAwait(false)) > 0)
                    {
                        await dst.WriteAsync(buffer, 0, read, ct).ConfigureAwait(false);
                        done += read;

                        if (progress != null)
                        {
                            progress.Report(done);
                        }
                    }

                    await dst.FlushAsync(ct).ConfigureAwait(false);
                }
            }
        }

        public static string Sha256File(string path)
        {
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 1 << 20))
            using (SHA256 sha = SHA256.Create())
            {
                return Convert.ToHexString(sha.ComputeHash(fs)).ToLowerInvariant();
            }
        }

        public static bool VerifySha256(string path, string expected)
        {
            if (string.IsNullOrEmpty(expected))
            {
                return false;
            }
            return Sha256File(path).Equals(expected.Trim().ToLowerInvariant(), StringComparison.Ordinal);
        }

        #endregion

        #region extract / sanity / staging

        public static bool ExtractExe(string zipPath, string outExePath)
        {
            using (ZipArchive zip = ZipFile.OpenRead(zipPath))
            {
                foreach (ZipArchiveEntry entry in zip.Entries)
                {
                    if (!Path.GetFileName(entry.FullName).Equals(ExeName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    Directory.CreateDirectory(Path.GetDirectoryName(outExePath));
                    entry.ExtractToFile(outExePath, true);
                    return new FileInfo(outExePath).Length > 50L * 1024 * 1024;
                }
            }
            return false;
        }

        public static bool HasFreeSpace(long bytes)
        {
            try
            {
                DriveInfo drive = new DriveInfo(Path.GetPathRoot(InstallDir));
                return drive.AvailableFreeSpace > bytes;
            }
            catch
            {
                return true;
            }
        }

        public static bool InstallDirWritable()
        {
            try
            {
                string probe = Path.Combine(InstallDir, "_writetest_" + Guid.NewGuid().ToString("N") + ".tmp");
                File.WriteAllBytes(probe, new byte[16]);
                File.Delete(probe);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static void CleanupStaging()
        {
            try
            {
                if (File.Exists(StagedZip))
                {
                    File.Delete(StagedZip);
                }
                if (File.Exists(StagedExe))
                {
                    File.Delete(StagedExe);
                }
                if (Directory.Exists(StagingDir) && Directory.GetFileSystemEntries(StagingDir).Length == 0)
                {
                    Directory.Delete(StagingDir);
                }
            }
            catch
            {
            }
        }

        #endregion

        #region hand the swap to another process

        static string BuildScript(int targetPid, string exe, string newExe, string backup, string staging)
        {
            StringBuilder ps = new StringBuilder();
            ps.Append("$ErrorActionPreference='SilentlyContinue'\n");
            ps.Append("$target=" + targetPid + "\n");
            ps.Append("$exited=$false\n");
            ps.Append("for($i=0;$i -lt 120 -and -not $exited;$i++){ if((Get-Process -Id $target -ErrorAction SilentlyContinue) -eq $null){ $exited=$true }else{ Start-Sleep -Milliseconds 500 } }\n");
            ps.Append("if(-not $exited){ exit 3 }\n");
            ps.Append("Start-Sleep -Milliseconds 2000\n");
            ps.Append("$exe='" + exe + "'\n");
            ps.Append("$new='" + newExe + "'\n");
            ps.Append("$backup='" + backup + "'\n");
            ps.Append("$staging='" + staging + "'\n");
            ps.Append("$exeLeaf=Split-Path -Leaf $exe\n");
            ps.Append("$backupLeaf=Split-Path -Leaf $backup\n");
            ps.Append("$swapped=$false\n");
            ps.Append("for($i=0;$i -lt 30 -and -not $swapped;$i++){\n");
            ps.Append("  try{\n");
            ps.Append("    if(Test-Path -LiteralPath $backup){ Remove-Item -LiteralPath $backup -Force }\n");
            ps.Append("    Rename-Item -LiteralPath $exe -NewName $backupLeaf -Force\n");
            ps.Append("    Move-Item -LiteralPath $new -Destination $exe -Force\n");
            ps.Append("    $swapped=$true\n");
            ps.Append("  }catch{ Start-Sleep -Milliseconds 1000 }\n");
            ps.Append("}\n");
            ps.Append("if(-not $swapped){\n");
            ps.Append("  if(-not (Test-Path -LiteralPath $exe) -and (Test-Path -LiteralPath $backup)){ Rename-Item -LiteralPath $backup -NewName $exeLeaf -Force }\n");
            ps.Append("  Remove-Item -LiteralPath $staging -Recurse -Force\n");
            ps.Append("  Start-Process -FilePath $exe\n");
            ps.Append("  exit 1\n");
            ps.Append("}\n");
            ps.Append("$p=Start-Process -FilePath $exe -PassThru\n");
            ps.Append("Start-Sleep -Seconds 6\n");
            ps.Append("if(($p -ne $null) -and ((Get-Process -Id $p.Id -ErrorAction SilentlyContinue) -eq $null)){\n");
            ps.Append("  Remove-Item -LiteralPath $exe -Force\n");
            ps.Append("  Rename-Item -LiteralPath $backup -NewName $exeLeaf -Force\n");
            ps.Append("  Remove-Item -LiteralPath $staging -Recurse -Force\n");
            ps.Append("  Start-Process -FilePath $exe\n");
            ps.Append("  exit 2\n");
            ps.Append("}\n");
            ps.Append("Remove-Item -LiteralPath $backup -Force\n");
            ps.Append("Remove-Item -LiteralPath $staging -Recurse -Force\n");
            ps.Append("exit 0\n");
            return ps.ToString();
        }

        public static void ApplyAndRestart(bool elevated)
        {
            string script = BuildScript(Process.GetCurrentProcess().Id, ExePath, StagedExe, BackupExe, StagingDir);
            string encoded = Convert.ToBase64String(Encoding.Unicode.GetBytes(script));

            ProcessStartInfo psi = new ProcessStartInfo
            {
                FileName = "powershell.exe",
                Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -EncodedCommand " + encoded,
            };

            if (elevated)
            {
                psi.UseShellExecute = true;
                psi.Verb = "runas";
            }
            else
            {
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
            }

            Process.Start(psi);
        }

        #endregion
    }
}
