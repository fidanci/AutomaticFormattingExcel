using System;
using System.IO;
using System.Net;

namespace AutomaticFormatting
{
    /// <summary>Finds the newest release on GitHub and puts it in place of the installed file.</summary>
    internal static class Updater
    {
        private const string Releases = "https://github.com/fidanci/AutomaticFormattingExcel/releases/";
        private static readonly string FileName = IntPtr.Size == 8 ? "AutomaticFormatting64.xll" : "AutomaticFormatting32.xll";
        private const int Timeout = 15000;

        public static Version Installed
        {
            get
            {
                var version = typeof(Updater).Assembly.GetName().Version;
                return new Version(version.Major, version.Minor, version.Build);
            }
        }

        /// <summary>"releases/latest" leads to the page of the newest version, ".../tag/v1.2.3".</summary>
        public static Version Newest()
        {
            var request = Request(Releases + "latest");
            request.Method = "HEAD";
            request.AllowAutoRedirect = false;
            using (var response = request.GetResponse())
                return VersionIn(response.Headers["Location"]);
        }

        internal static Version VersionIn(string address)
        {
            int tag = address?.LastIndexOf("/tag/v", StringComparison.Ordinal) ?? -1;
            if (tag >= 0 && Version.TryParse(address.Substring(tag + 6), out var version)) return version;
            throw new InvalidDataException("GitHub'da sürüm bulunamadı.");
        }

        /// <summary>
        /// Windows lets a file in use be renamed but not overwritten, so the running one steps aside.
        /// Excel loads the new one the next time it starts.
        /// </summary>
        public static void Install(Version version, string installed)
        {
            string fresh = installed + ".new", old = installed + ".old";
            Download(Releases + "download/v" + version + "/" + FileName, fresh);
            // Another Excel window may still use the file from an earlier update.
            if (!TryDelete(old)) old = installed + "." + DateTime.Now.Ticks + ".old";
            File.Move(installed, old);
            try
            {
                File.Move(fresh, installed);
            }
            catch
            {
                File.Move(old, installed);
                throw;
            }
        }

        /// <summary>Deletes what earlier updates left behind.</summary>
        public static void CleanUp(string installed)
        {
            try
            {
                foreach (string file in Directory.GetFiles(Path.GetDirectoryName(installed), Path.GetFileName(installed) + ".*"))
                    if (file.EndsWith(".old") || file.EndsWith(".new")) TryDelete(file);
            }
            catch (Exception e) when (e is IOException || e is UnauthorizedAccessException) { }
        }

        private static void Download(string address, string path)
        {
            using (var response = Request(address).GetResponse())
            {
                using (var source = response.GetResponseStream())
                using (var file = File.Create(path))
                    source.CopyTo(file);
                if (new FileInfo(path).Length == response.ContentLength && IsProgram(path)) return;
            }
            File.Delete(path);
            throw new InvalidDataException("Dosya eksik indi.");
        }

        private static bool IsProgram(string path)
        {
            using (var file = File.OpenRead(path)) return file.ReadByte() == 'M' && file.ReadByte() == 'Z';
        }

        private static bool TryDelete(string path)
        {
            try { File.Delete(path); return true; }
            catch (Exception e) when (e is IOException || e is UnauthorizedAccessException) { return false; }
        }

        private static HttpWebRequest Request(string address)
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var request = (HttpWebRequest)WebRequest.Create(address);
            request.UserAgent = "AutomaticFormatting";
            request.Timeout = request.ReadWriteTimeout = Timeout;
            return request;
        }
    }
}
