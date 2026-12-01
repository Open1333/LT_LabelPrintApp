using System;
using System.IO;
using System.Windows.Forms;

namespace RickyLabelPrintApp
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += (_, e) => LogCrash("UI Thread", e.Exception);
            AppDomain.CurrentDomain.UnhandledException += (_, e) =>
                LogCrash("Background Thread", e.ExceptionObject as Exception);

            ApplicationConfiguration.Initialize();
            Application.Run(new MainForm());
        }

        private static void LogCrash(string source, Exception? ex)
        {
            try
            {
                string logDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "RickyLabelPrintApp");
                Directory.CreateDirectory(logDir);

                string logPath = Path.Combine(logDir, "crash.log");
                File.AppendAllText(logPath,
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] ({source})\r\n{ex}\r\n\r\n");
            }
            catch { }
        }
    }
}
