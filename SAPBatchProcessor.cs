using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace RickyLabelPrintApp
{
    public class SAPBatchProcessor
    {
        private readonly Func<string> _targetDirGetter;
        private readonly Action<string> _log;
        private readonly Action<string, string> _updateRowStatus;
        private readonly Action<string, bool, string?> _updateBanner;

        public bool StopRequested { get; private set; }
        public bool IsRunning { get; private set; }
        public int CountdownSeconds { get; set; } = 3;

        public SAPBatchProcessor(
            Func<string> targetDirGetter,
            Action<string> logCallback,
            Action<string, string> rowStatusCallback,
            Action<string, bool, string?> statusBannerCallback)
        {
            _targetDirGetter = targetDirGetter;
            _log = logCallback;
            _updateRowStatus = rowStatusCallback;
            _updateBanner = statusBannerCallback;
        }

        private readonly Action<int, string>? _updateRowStatusByIndex;

        public SAPBatchProcessor(
            Func<string> targetDirGetter,
            Action<string> logCallback,
            Action<int, string> rowStatusByIndexCallback,
            Action<string, bool, string?> statusBannerCallback)
        {
            _targetDirGetter = targetDirGetter;
            _log = logCallback;
            _updateRowStatus = (_, _) => { };
            _updateRowStatusByIndex = rowStatusByIndexCallback;
            _updateBanner = statusBannerCallback;
        }

        public void RequestStop() => StopRequested = true;

        private bool SmartSleep(double seconds)
        {
            DateTime end = DateTime.Now.AddSeconds(seconds);
            while (DateTime.Now < end)
            {
                if (StopRequested || Win32Helper.IsQPressed())
                {
                    StopRequested = true;
                    return false;
                }
                Thread.Sleep(50);
            }
            return true;
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        public IntPtr GetSapHwnd()
        {
            string[] sessionKeywords = { "SAP EASY ACCESS", "DISPLAY PRODUCTION ORDER", "PRODUCTION ORDER", "SAP GUI", "PRP(" };
            string[] logonKeywords = { "SAP LOGON" };

            var windows = Win32Helper.GetAllVisibleWindows();
            var sapWindows = new List<(IntPtr Handle, string Title)>();

            foreach (var (hWnd, title) in windows)
            {
                try
                {
                    GetWindowThreadProcessId(hWnd, out uint pid);
                    string procName = Process.GetProcessById((int)pid).ProcessName.ToUpperInvariant();
                    if (procName.Contains("SAPLOGON") || procName.Contains("SAPLGPAD") || procName.Contains("SAPGUI"))
                        sapWindows.Add((hWnd, title));
                }
                catch { }
            }

            // 1. Prefer an already-open SAP GUI session window
            foreach (var (hWnd, title) in sapWindows)
            {
                string upper = title.ToUpperInvariant();
                if (sessionKeywords.Any(k => upper.Contains(k)))
                    return hWnd;
            }

            // 2. Fallback to SAP Logon window
            foreach (var (hWnd, title) in sapWindows)
            {
                string upper = title.ToUpperInvariant();
                if (logonKeywords.Any(k => upper.Contains(k)))
                    return hWnd;
            }

            return IntPtr.Zero;
        }
        public bool OpenAndMaximizeSap()
        {
            IntPtr sapHwnd = GetSapHwnd();
            if (sapHwnd != IntPtr.Zero)
            {
                string title = Win32Helper.GetWindowTitle(sapHwnd).ToUpperInvariant();

                // If only SAP Logon is open, launch "PRP: Production DC Asia-Pacific Shortcut"
                if (title.Contains("SAP LOGON"))
                {
                    _log("SAP Logon detected. Launching 'PRP: Production DC Asia-Pacific Shortcut'...");
                    Win32Helper.ShowWindow(sapHwnd, Win32Helper.SW_MAXIMIZE);
                    Thread.Sleep(300);
                    Win32Helper.SetForegroundWindow(sapHwnd);
                    Thread.Sleep(300);

                    Win32Helper.SendKeysWait("PRP: Production DC Asia-Pacific Shortcut");
                    Thread.Sleep(300);
                    Win32Helper.SendKeysWait("{ENTER}");

                    // Wait up to 10 seconds for the SAP session window to open
                    for (int i = 0; i < 20; i++)
                    {
                        if (StopRequested || Win32Helper.IsQPressed()) return false;
                        Thread.Sleep(500);

                        IntPtr sessionHwnd = GetSapHwnd();
                        if (sessionHwnd != IntPtr.Zero &&
                            !Win32Helper.GetWindowTitle(sessionHwnd).ToUpperInvariant().Contains("SAP LOGON"))
                        {
                            Win32Helper.ShowWindow(sessionHwnd, Win32Helper.SW_MAXIMIZE);
                            Thread.Sleep(300);
                            Win32Helper.SetForegroundWindow(sessionHwnd);
                            Thread.Sleep(400);
                            return true;
                        }
                    }

                    _log("⚠️ Timed out waiting for PRP: Production DC Asia-Pacific Shortcut to open.");
                    return false;
                }

                // Already in an active SAP GUI session — skip SAP Logon step
                Win32Helper.ShowWindow(sapHwnd, Win32Helper.SW_MAXIMIZE);
                Thread.Sleep(300);
                Win32Helper.SetForegroundWindow(sapHwnd);
                Thread.Sleep(400);
                return true;
            }

            string[] sapPaths =
            {
                @"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe",
                @"C:\Program Files\SAP\FrontEnd\SAPgui\saplogon.exe"
            };
            foreach (var p in sapPaths)
            {
                if (File.Exists(p))
                {
                    _log($"Launching SAP Logon directly from: {p}...");
                    Process.Start(p);
                    Thread.Sleep(4000);
                    return OpenAndMaximizeSap();
                }
            }
            return false;
        }

        private void EnsureSapFocused()
        {
            IntPtr fg = Win32Helper.GetForegroundWindow();
            string fgTitle = Win32Helper.GetWindowTitle(fg).ToUpperInvariant();
            if (!fgTitle.Contains("SAP") && !fgTitle.Contains("PRODUCTION ORDER") && !fgTitle.Contains("PRP("))
            {
                OpenAndMaximizeSap();
            }
        }

        public void DismissEmbeddedSapPopup()
        {
            if (StopRequested || Win32Helper.IsQPressed()) { StopRequested = true; return; }
            Win32Helper.SendKeysWait("{ESC}");
            if (!SmartSleep(0.15)) return;
        }

        private void NavigateToCleanCo03()
        {
            try
            {
                if (StopRequested || Win32Helper.IsQPressed()) { StopRequested = true; return; }
                EnsureSapFocused();
                Win32Helper.SendKeysWait("^/");
                if (!SmartSleep(0.25)) return;
                Win32Helper.SendKeysWait("{BACKSPACE}/nCO03{ENTER}");
                SmartSleep(1.2);
            }
            catch { }
        }

        private bool ProcessSingleOrderOmsRpa(int rowIdx, string orderNo)
        {
            try
            {
                if (StopRequested) return false;
                EnsureSapFocused();

                // 1. Key in Production Order Number & press Enter
                _updateRowStatusByIndex?.Invoke(rowIdx, "Keying Order... ⌨️");
                Win32Helper.SendKeysWait("^a{BACKSPACE}" + orderNo + "{ENTER}");
                if (!SmartSleep(1.6)) return false;

                // Clear any Information popups on order open
                var (isErr, isInfo, popupTitle) = CheckSapPopup();
                while (isInfo)
                {
                    Win32Helper.SendKeysWait("{ENTER}");
                    if (!SmartSleep(0.8)) return false;
                    (isErr, isInfo, popupTitle) = CheckSapPopup();
                }

                if (isErr)
                {
                    _log($"⚠️ Error opening Order {orderNo} ('{popupTitle}').");
                    Win32Helper.SendKeysWait("{ESC}");
                    if (!SmartSleep(0.4)) return false;
                    NavigateToCleanCo03();
                    return false;
                }

                // 2. Press Ctrl + P to trigger Print in CO03
                _updateRowStatusByIndex?.Invoke(rowIdx, "Pressing Ctrl+P... 🖨️");
                Win32Helper.SendKeysWait("^p");
                if (!SmartSleep(1.4)) return false;

                // 3. Clear all pre-print Information popups (e.g. "already printed")
                (isErr, isInfo, popupTitle) = CheckSapPopup();
                while (isInfo)
                {
                    _log($"ℹ️ SAP Information on Order {orderNo} ('{popupTitle}') -> Pressing Enter to continue.");
                    Win32Helper.SendKeysWait("{ENTER}");
                    if (!SmartSleep(1.2)) return false;
                    (isErr, isInfo, popupTitle) = CheckSapPopup();
                }

                if (isErr)
                {
                    _log($"❌ Print blocked for Order {orderNo} ('{popupTitle}'). Moving to next row.");
                    Win32Helper.SendKeysWait("{ESC}");
                    if (!SmartSleep(0.4)) return false;
                    Win32Helper.SendKeysWait("{F12}");
                    if (!SmartSleep(0.4)) return false;
                    NavigateToCleanCo03();
                    return false;
                }

                // 4. Confirm Green Tick (✔ = Enter) on Print Dialog
                _updateRowStatusByIndex?.Invoke(rowIdx, "Confirming Tick ✔...");
                Win32Helper.SendKeysWait("{ENTER}");
                if (!SmartSleep(2.2)) return false; // Wait for SAP to generate OMS spool

                // 5. Clear any post-print Information popups
                (isErr, isInfo, popupTitle) = CheckSapPopup();
                while (isInfo)
                {
                    Win32Helper.SendKeysWait("{ENTER}");
                    if (!SmartSleep(1.0)) return false;
                    (isErr, isInfo, popupTitle) = CheckSapPopup();
                }

                if (isErr)
                {
                    _log($"❌ Post-print error for Order {orderNo} ('{popupTitle}').");
                    Win32Helper.SendKeysWait("{ESC}");
                    if (!SmartSleep(0.4)) return false;
                    NavigateToCleanCo03();
                    return false;
                }

                // 6. Back out cleanly to initial CO03 screen & let OMS spool commit
                _updateRowStatusByIndex?.Invoke(rowIdx, "Committing Spool... 📨");
                NavigateToCleanCo03();
                if (!SmartSleep(0.8)) return false;
                return true;
            }
            catch (Exception ex)
            {
                _log($"Error on order {orderNo}: {ex.Message}");
                if (!StopRequested) NavigateToCleanCo03();
                return false;
            }
        }

        public void ProcessOrdersOms(
            List<(int GridRowIndex, string OrderNo)> ordersList,
            string omsDevice,
            Action onFinishedCallback)
        {
            IsRunning = true;
            StopRequested = false;
            Win32Helper.ResetQStop();

            // Dedicated 20ms watcher thread so pressing 'Q' stops immediately
            var qWatcher = new Thread(() =>
            {
                while (IsRunning && !StopRequested)
                {
                    if (Win32Helper.IsQPressed())
                    {
                        StopRequested = true;
                        break;
                    }
                    Thread.Sleep(20);
                }
            })
            {
                IsBackground = true
            };
            qWatcher.Start();

            int total = ordersList.Count;
            int successCount = 0;
            int failCount = 0;

            _log($"Starting CO03 -> OMS Batch for {total} orders...");

            // 1. Initial countdown prompting the user to open SAP
            for (int i = CountdownSeconds; i > 0; i--)
            {
                if (StopRequested || Win32Helper.IsQPressed())
                {
                    StopRequested = true;
                    break;
                }

                _updateBanner($"⏳ Starting in {i}s — Please OPEN SAP now! [Press 'Q' to abort]", false, "blue");
                if (!SmartSleep(1.0)) break;
            }

            if (StopRequested)
            {
                IsRunning = false;
                _log("🛑 Batch cancelled during countdown.");
                _updateBanner("🛑 Stopped during countdown.", true, "red");
                onFinishedCallback();
                return;
            }

            // 2. Locate and maximize SAP window
            _updateBanner($"Connecting to SAP window... (0/{total})", false, "blue");
            if (!OpenAndMaximizeSap())
            {
                _log("❌ Could not find or open SAP GUI. Please open SAP and log in.");
                _updateBanner("❌ SAP window not found. Please open SAP and try again.", true, "red");
                IsRunning = false;
                onFinishedCallback();
                return;
            }

            if (!StopRequested)
                NavigateToCleanCo03();

            // 3. Process each queued Production Order row
            for (int idx = 0; idx < total; idx++)
            {
                var (rowIdx, orderNo) = ordersList[idx];

                if (StopRequested || Win32Helper.IsQPressed())
                {
                    StopRequested = true;
                    _log("🛑 Emergency stop ('Q') triggered! Halting batch immediately.");
                    _updateRowStatusByIndex?.Invoke(rowIdx, "Stopped ⏹");
                    _updateBanner("🛑 Emergency Stop triggered ('Q' pressed).", true, "red");
                    break;
                }

                _updateBanner($"[{idx + 1}/{total}] Order {orderNo} -> OMS... [Press 'Q' to Stop]", false, "blue");
                _log($"--- [{idx + 1}/{total}] Order: {orderNo} ---");

                bool ok = ProcessSingleOrderOmsRpa(rowIdx, orderNo);

                if (StopRequested || Win32Helper.IsQPressed())
                {
                    StopRequested = true;
                    _log("🛑 Emergency stop ('Q') triggered! Halting batch immediately.");
                    _updateRowStatusByIndex?.Invoke(rowIdx, "Stopped ⏹");
                    _updateBanner("🛑 Emergency Stop triggered ('Q' pressed).", true, "red");
                    break;
                }

                if (ok)
                {
                    successCount++;
                    _updateRowStatusByIndex?.Invoke(rowIdx, "Sent to OMS ✅");
                    _log($"✅ Order {orderNo} sent to OMS.");
                }
                else
                {
                    failCount++;
                    _updateRowStatusByIndex?.Invoke(rowIdx, "Failed ❌");
                    _log($"❌ Order {orderNo} failed.");
                }

                if (!SmartSleep(0.15)) break;
            }

            IsRunning = false;

            if (!StopRequested)
            {
                string summary = $"🏁 Done: {successCount} Sent, {failCount} Failed ({total} total).";
                _log(summary);
                _updateBanner(summary, false, failCount == 0 ? "green" : "orange");
            }

            onFinishedCallback();
        }

        private (bool isError, bool isInfo, string title) CheckSapPopup()
        {
            string[] excludes = { "CHROME", "EDGE", "FIREFOX", "OUTLOOK", "EXCEL", "AUTO-SAVER", "LABEL GENERATOR", "VISUAL STUDIO" };

            foreach (var (_, title) in Win32Helper.GetAllVisibleWindows())
            {
                string upper = title.ToUpperInvariant();
                if (excludes.Any(ex => upper.Contains(ex)))
                    continue;

                if (upper.Contains("STATUS MANAGEMENT") ||
                    upper.Contains("CANNOT BE CARRIED OUT") ||
                    upper.Contains("ERROR"))
                {
                    return (true, false, title);
                }

                if (upper.Contains("INFORMATION") && !upper.Contains("STATUS"))
                {
                    return (false, true, title);
                }
            }
            return (false, false, "");
        }

    }
}
