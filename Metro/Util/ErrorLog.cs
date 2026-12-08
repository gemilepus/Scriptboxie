using System;
using System.Diagnostics;
using System.IO;

namespace Metro
{
    public static class ErrorLog
    {
        private static readonly object locker = new object();

        private static string LogPath = null;

        private static string GetLogPath()
        {
            if (LogPath != null) return LogPath;

            string dir;
            try
            {
                dir = Path.GetDirectoryName(Process.GetCurrentProcess().MainModule.FileName);
            }
            catch
            {
                dir = Path.GetTempPath();
            }

            LogPath = Path.Combine(dir, "Scriptboxie-error.log");
            return LogPath;
        }

        public static void Write(string where, Exception ex)
        {
            try
            {
                string text =
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") +
                    "  " + where + "\n" +
                    (ex == null ? "(no exception)" : ex.ToString()) +
                    "\n\n";

                lock (locker)
                {
                    File.AppendAllText(GetLogPath(), text);
                }
            }
            catch
            {

            }
        }
    }
}
