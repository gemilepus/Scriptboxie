using System;
using System.Threading;

namespace Metro
{
    public static class ClipboardSafe
    {
        private const int RetryCount = 4;
        private const int RetryDelayMs = 100;

        /// <summary>Text on the clipboard, or <paramref name="fallback"/> when unreadable.</summary>
        public static string GetText(string fallback)
        {
            Exception last = null;

            for (int i = 0; i < RetryCount; i++)
            {
                try
                {
                    return System.Windows.Clipboard.GetText();
                }
                catch (Exception ex)
                {
                    last = ex;
                    if (i < RetryCount - 1) Thread.Sleep(RetryDelayMs);
                }
            }

            ErrorLog.Write("ClipboardSafe.GetText failed, keeping previous value", last);
            return fallback;
        }

        /// <summary>True when the text really made it to the clipboard.</summary>
        public static bool SetText(string text)
        {
            Exception last = null;

            for (int i = 0; i < RetryCount; i++)
            {
                try
                {
                    System.Windows.Clipboard.SetText(text == null ? "" : text);
                    return true;
                }
                catch (Exception ex)
                {
                    last = ex;
                    if (i < RetryCount - 1) Thread.Sleep(RetryDelayMs);
                }
            }

            ErrorLog.Write("ClipboardSafe.SetText failed, clipboard unchanged", last);
            return false;
        }
    }
}
