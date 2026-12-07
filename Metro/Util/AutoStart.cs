using Microsoft.Win32;
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Security.Principal;

namespace Metro
{
    public static class AutoStart
    {
        const string subkey = "Software\\Microsoft\\Windows\\CurrentVersion\\Run";
        const string key = "Scriptboxie";
        const string taskName = "Scriptboxie";

        public enum Result { Success, Failed, Cancelled }

        public static void SetAutoStart(bool enable)
        {
            string val = '"' + System.IO.Path.GetDirectoryName(Process.GetCurrentProcess().MainModule.FileName) + '\\' + key + ".exe" + '"';

            if (enable)
            {
                try
                {
                    RegistryKey RegK = Registry.CurrentUser.OpenSubKey(subkey, true);
                    if (RegK == null)
                    {
                        RegK = Registry.CurrentUser.CreateSubKey(subkey, true);
                    }
                    RegK.SetValue(key, val);
                    RegK.Close();
                }
                catch
                {
                    Console.WriteLine("Failed to set registry");
                }
            }
            else {
                try
                {
                    RegistryKey RegK = Registry.CurrentUser.OpenSubKey(subkey, true);
                    if (RegK != null)
                    {
                        RegK.DeleteValue(key, false);
                        RegK.Close();
                    }
                }
                catch
                {
                    Console.WriteLine("Failed to delete registry");
                }
            }

        }

        #region Task Scheduler(administrator)

        public static bool IsElevated()
        {
            try
            {
                return new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator);
            }
            catch
            {
                return false;
            }
        }

        public static bool IsTaskRegistered()
        {
            string error;
            return RunSchTasks("/Query /TN \"" + taskName + "\"", out error) == 0;
        }

        public static Result SetScheduledAutoStart(bool enable, out string error)
        {
            error = "";

            if (!enable && !IsTaskRegistered())
            {
                return Result.Success;
            }

            string args;
            if (enable)
            {
                args = "/Create /F /TN \"" + taskName + "\" /SC ONLOGON /RL HIGHEST /TR \"\\\"" + ExePath() + "\\\"\"";
            }
            else
            {
                args = "/Delete /TN \"" + taskName + "\" /F";
            }

            if (!IsElevated())
            {
                if (RunSchTasksElevated(args) == Result.Cancelled)
                {
                    return Result.Cancelled;
                }
            }
            else
            {
                if (RunSchTasks(args, out error) != 0)
                {
                    return Result.Failed;
                }
            }

            if (IsTaskRegistered() == enable)
            {
                return Result.Success;
            }

            return Result.Failed;
        }

        private static string ExePath()
        {
            return Process.GetCurrentProcess().MainModule.FileName;
        }

        private static int RunSchTasks(string args, out string error)
        {
            error = "";

            ProcessStartInfo psi = new ProcessStartInfo("schtasks.exe", args);
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;

            try
            {
                using (Process p = Process.Start(psi))
                {
                    string stdOut = p.StandardOutput.ReadToEnd();
                    string stdErr = p.StandardError.ReadToEnd();
                    p.WaitForExit();

                    error = (stdErr + " " + stdOut).Trim();
                    return p.ExitCode;
                }
            }
            catch
            {
                return -1;
            }
        }

        private static Result RunSchTasksElevated(string args)
        {
            ProcessStartInfo psi = new ProcessStartInfo("schtasks.exe", args);
            psi.UseShellExecute = true;
            psi.Verb = "runas";

            try
            {
                using (Process p = Process.Start(psi))
                {
                    p.WaitForExit();
                    return Result.Success;
                }
            }
            catch (Win32Exception)
            {
                return Result.Cancelled;
            }
            catch
            {
                return Result.Failed;
            }
        }

        #endregion
    }
}
