using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;

namespace RickyLabelPrintApp
{
    public class SAPPrintListener
    {
        private readonly Func<string> _targetDirGetter;
        private readonly Action<string, string> _onOrderDetected;
        private readonly Action<string> _log;
        private readonly Action<string> _clipboardSetter;
        private readonly Func<string>? _manualOrderGetter;

        public bool IsRunning { get; private set; }
        public string CurrentOrderNo { get; set; } = "";
        private string _lastReportedOrder = "";
        private readonly Dictionary<string, (string OrderNo, string Src)> _sessionOrders = new();
        private string _preferredSessionId = "";

        [DllImport("ole32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern int CoGetObject(
            string pszName,
            IntPtr pBindOptions,
            [In] ref Guid riid,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppv);

        [DllImport("user32.dll")]
        private static extern IntPtr GetParent(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);
        private const uint GA_ROOT = 2;

        public SAPPrintListener(
            Func<string> targetDirGetter,
            Action<string, string> onOrderDetected,
            Action<string> logCallback,
            Action<string> clipboardSetter,
            Func<string>? manualOrderGetter = null)
        {
            _targetDirGetter = targetDirGetter;
            _onOrderDetected = onOrderDetected;
            _log = logCallback;
            _clipboardSetter = clipboardSetter;
            _manualOrderGetter = manualOrderGetter;
        }

        public void Start()
        {
            if (!IsRunning)
            {
                IsRunning = true;
                _lastReportedOrder = "";
                var t = new Thread(Worker) { IsBackground = true };
                t.SetApartmentState(ApartmentState.STA); // Required for COM SAPGUI Scripting
                t.Start();
            }
        }

        public void Stop() => IsRunning = false;

        // =====================================================================
        // COM HELPER METHODS FOR LATE-BOUND SAP GUI SCRIPTING
        // =====================================================================
        private static object? GetComProperty(object? comObj, string propName)
        {
            if (comObj == null) return null;
            try
            {
                return comObj.GetType().InvokeMember(
                    propName,
                    BindingFlags.GetProperty,
                    null,
                    comObj,
                    null);
            }
            catch { return null; }
        }

        private static object? CallComMethod(object? comObj, string methodName, params object[] args)
        {
            if (comObj == null) return null;
            try
            {
                return comObj.GetType().InvokeMember(
                    methodName,
                    BindingFlags.InvokeMethod | BindingFlags.GetProperty,
                    null,
                    comObj,
                    args);
            }
            catch { return null; }
        }

        private static object? GetSapScriptingEngine()
        {
            try
            {
                Guid iidDispatch = new Guid("00020400-0000-0000-C000-000000000046"); // IDispatch
                int hr = CoGetObject("SAPGUI", IntPtr.Zero, ref iidDispatch, out object sapGuiAuto);
                if (hr == 0 && sapGuiAuto != null)
                {
                    return GetComProperty(sapGuiAuto, "GetScriptingEngine") ?? CallComMethod(sapGuiAuto, "GetScriptingEngine");
                }
            }
            catch { }
            return null;
        }

        private static Dictionary<IntPtr, int> GetZOrderMap()
        {
            var zMap = new Dictionary<IntPtr, int>();
            int rank = 0;
            Win32Helper.EnumWindows((hWnd, _) =>
            {
                if (Win32Helper.IsWindowVisible(hWnd))
                {
                    zMap[hWnd] = rank++;
                }
                return true;
            }, IntPtr.Zero);
            return zMap;
        }

        private static HashSet<IntPtr> GetSessionHwndSet(object session)
        {
            var hwnds = new HashSet<IntPtr>();
            try
            {
                object? wnd0 = CallComMethod(session, "FindById", "wnd[0]");
                object? handleObj = GetComProperty(wnd0, "Handle");
                if (handleObj != null && long.TryParse(handleObj.ToString(), out long hVal) && hVal != 0)
                {
                    IntPtr h = new IntPtr(hVal);
                    hwnds.Add(h);
                    IntPtr parentH = GetParent(h);
                    if (parentH != IntPtr.Zero) hwnds.Add(parentH);
                    IntPtr rootH = GetAncestor(h, GA_ROOT);
                    if (rootH != IntPtr.Zero) hwnds.Add(rootH);
                }
            }
            catch { }
            return hwnds;
        }

        private string? FindAufnrRecursive(object? container, int depth = 0)
        {
            if (container == null || depth > 5) return null;
            object? children = GetComProperty(container, "Children");
            if (children == null) return null;

            int count = Convert.ToInt32(GetComProperty(children, "Count") ?? 0);
            for (int idx = 0; idx < count; idx++)
            {
                try
                {
                    object? child = CallComMethod(children, "ElementAt", idx) ?? CallComMethod(children, "Item", idx);
                    if (child == null) continue;

                    string name = (GetComProperty(child, "Name")?.ToString() ?? "").ToUpperInvariant();
                    string cid = (GetComProperty(child, "Id")?.ToString() ?? "").ToUpperInvariant();

                    if (name.Contains("AUFNR") || cid.Contains("AUFNR"))
                    {
                        string val = (GetComProperty(child, "Text")?.ToString() ?? "").Trim();
                        if (val.Length >= 7 && val.All(char.IsDigit))
                            return val;
                    }

                    string? res = FindAufnrRecursive(child, depth + 1);
                    if (!string.IsNullOrEmpty(res)) return res;
                }
                catch { }
            }
            return null;
        }

        private (string? OrderNo, string? Src) ExtractOrderFromSession(object session)
        {
            // 1. Check popup dialogs (wnd[1])
            try
            {
                object? wnd1 = CallComMethod(session, "FindById", "wnd[1]");
                if (wnd1 != null)
                {
                    foreach (string ctrlType in new[] { "GuiTextField", "GuiCTextField", "GuiLabel" })
                    {
                        object? found = CallComMethod(wnd1, "FindByName", "CAUFVD-AUFNR", ctrlType);
                        string val = (GetComProperty(found, "Text")?.ToString() ?? "").Trim();
                        if (val.Length >= 7 && val.All(char.IsDigit))
                            return (val, "SAP Popup");
                    }

                    string? res = FindAufnrRecursive(wnd1);
                    if (!string.IsNullOrEmpty(res)) return (res, "SAP Popup");
                }
            }
            catch { }

            // 2. Native SAP FindByName on wnd[0] (works across ALL subscreen numbers 0110, 0115, 0120, etc.)
            try
            {
                object? wnd0 = CallComMethod(session, "FindById", "wnd[0]");
                if (wnd0 != null)
                {
                    foreach (string fieldName in new[] { "CAUFVD-AUFNR", "AFPOD-AUFNR", "AUFNR" })
                    {
                        foreach (string ctrlType in new[] { "GuiTextField", "GuiCTextField" })
                        {
                            object? ctrl = CallComMethod(wnd0, "FindByName", fieldName, ctrlType);
                            string val = (GetComProperty(ctrl, "Text")?.ToString() ?? "").Trim();
                            if (val.Length >= 7 && val.All(char.IsDigit))
                                return (val, "SAP Screen Control");
                        }
                    }
                }
            }
            catch { }

            // 3. Direct fast paths fallback
            string[] fieldIds =
            {
                "wnd[0]/usr/subHEADER:SAPLCOKO1:0115/txtCAUFVD-AUFNR",
                "wnd[0]/usr/subSUB_ALL:SAPLCOKO1:0115/txtCAUFVD-AUFNR",
                "wnd[0]/usr/subHEADER:SAPLCOKO1:0110/txtCAUFVD-AUFNR",
                "wnd[0]/usr/subHEADER:SAPLCOKO1:0120/txtCAUFVD-AUFNR",
                "wnd[0]/usr/subHEADER:SAPLCOKO1:0130/txtCAUFVD-AUFNR",
                "wnd[0]/usr/txtCAUFVD-AUFNR",
                "wnd[0]/usr/ctxtCAUFVD-AUFNR",
                "wnd[0]/usr/subSUB_ALL:SAPLCOKO1:0115/ctxtCAUFVD-AUFNR",
                "wnd[0]/usr/subSUB_ALL:SAPLCOKO1:0100/ctxtCAUFVD-AUFNR",
                "wnd[0]/usr/subHEADER:SAPLCOKO1:0115/ctxtCAUFVD-AUFNR"
            };

            foreach (string fid in fieldIds)
            {
                object? ctrl = CallComMethod(session, "FindById", fid);
                string val = (GetComProperty(ctrl, "Text")?.ToString() ?? "").Trim();
                if (val.Length >= 7 && val.All(char.IsDigit))
                    return (val, "SAP Screen Control");
            }

            // 4. Recursive fallback on wnd[0]/usr
            try
            {
                object? usr = CallComMethod(session, "FindById", "wnd[0]/usr");
                string? val = FindAufnrRecursive(usr);
                if (!string.IsNullOrEmpty(val))
                    return (val, "SAP Screen Control");
            }
            catch { }

            // 5. Check SAP Status Bar
            try
            {
                object? sbar = CallComMethod(session, "FindById", "wnd[0]/sbar");
                string sbarText = GetComProperty(sbar, "Text")?.ToString() ?? "";
                var m = Regex.Match(sbarText, @"\b(2\d{7})\b");
                if (m.Success) return (m.Groups[1].Value, "SAP Status Bar");
            }
            catch { }

            // 6. Check SAP Window Title
            try
            {
                object? wnd0 = CallComMethod(session, "FindById", "wnd[0]");
                string titleText = GetComProperty(wnd0, "Text")?.ToString() ?? "";
                var m = Regex.Match(titleText, @"\b(2\d{7})\b");
                if (m.Success) return (m.Groups[1].Value, "SAP Window Title");
            }
            catch { }

            return (null, null);
        }

        public (string? OrderNo, string? Src) GetOrderFromSapGui()
        {
            try
            {
                object? app = GetSapScriptingEngine();
                if (app == null) return (null, null);

                object? appChildren = GetComProperty(app, "Children");
                int connCount = Convert.ToInt32(GetComProperty(appChildren, "Count") ?? 0);
                if (connCount == 0) return (null, null);

                IntPtr fgHwnd = Win32Helper.GetForegroundWindow();
                var zMap = GetZOrderMap();
                var candidates = new List<(int ZRank, int IsPref, string SessId, string OrderNo, string Src)>();

                for (int cIdx = 0; cIdx < connCount; cIdx++)
                {
                    object? conn = CallComMethod(appChildren, "ElementAt", cIdx) ?? CallComMethod(appChildren, "Item", cIdx);
                    object? sessChildren = GetComProperty(conn, "Children");
                    int sessCount = Convert.ToInt32(GetComProperty(sessChildren, "Count") ?? 0);

                    for (int sIdx = 0; sIdx < sessCount; sIdx++)
                    {
                        string sessId = $"c{cIdx}_s{sIdx}";
                        object? session = CallComMethod(sessChildren, "ElementAt", sIdx) ?? CallComMethod(sessChildren, "Item", sIdx);
                        if (session == null) continue;

                        bool isBusy = Convert.ToBoolean(GetComProperty(session, "Busy") ?? false);
                        if (isBusy)
                        {
                            if (_sessionOrders.TryGetValue(sessId, out var cached))
                                return (cached.OrderNo, $"{cached.Src} (Active Print)");
                            continue;
                        }

                        var hwndSet = GetSessionHwndSet(session);
                        var ranks = hwndSet.Where(h => zMap.ContainsKey(h)).Select(h => zMap[h]).ToList();
                        int zRank = ranks.Any() ? ranks.Min() : 9999;

                        if (fgHwnd != IntPtr.Zero && hwndSet.Contains(fgHwnd))
                        {
                            zRank = -1;
                            _preferredSessionId = sessId;
                        }

                        var (orderNo, src) = ExtractOrderFromSession(session);
                        if (!string.IsNullOrEmpty(orderNo) && !string.IsNullOrEmpty(src))
                        {
                            if (!_sessionOrders.TryGetValue(sessId, out var prev) || prev.OrderNo != orderNo)
                                _preferredSessionId = sessId;

                            _sessionOrders[sessId] = (orderNo, src);
                            int isPref = (sessId == _preferredSessionId) ? 0 : 1;
                            candidates.Add((zRank, isPref, sessId, orderNo, src));
                        }
                        else
                        {
                            _sessionOrders.Remove(sessId);
                        }
                    }
                }

                if (candidates.Any())
                {
                    var best = candidates
                        .OrderBy(x => x.ZRank == -1 ? 0 : 1)
                        .ThenBy(x => x.IsPref)
                        .ThenBy(x => x.ZRank)
                        .First();
                    return (best.OrderNo, best.Src);
                }
            }
            catch { }
            return (null, null);
        }

        private (string? OrderNo, string? Src) GetOrderFromWindowsUi()
        {
            string[] keys = { "SAP", "PRP", "CO03", "DISPLAY", "ORDER", "SGPP" };
            foreach (var (_, title) in Win32Helper.GetAllVisibleWindows())
            {
                string upper = title.ToUpperInvariant();
                if (keys.Any(k => upper.Contains(k)))
                {
                    var m = Regex.Match(title, @"\b(2\d{7})\b");
                    if (m.Success) return (m.Groups[1].Value, "Window Title");
                }
            }
            return (null, null);
        }

        private void Worker()
        {
            while (IsRunning)
            {
                // 1. Poll SAP GUI Scripting first, then fallback to Windows UI Title
                var (detectedOrder, src) = GetOrderFromSapGui();
                if (string.IsNullOrEmpty(detectedOrder))
                    (detectedOrder, src) = GetOrderFromWindowsUi();

                if (!string.IsNullOrEmpty(detectedOrder))
                {
                    CurrentOrderNo = detectedOrder;
                    if (detectedOrder != _lastReportedOrder)
                    {
                        _lastReportedOrder = detectedOrder;
                        _onOrderDetected(detectedOrder, src ?? "SAP Screen Control");
                        _log($"🔍 Detected Active Order: {detectedOrder} ({src})");
                    }
                }

                // 2. Check if Windows 'Save Print Output As' dialog is open
                var saveDialogs = Win32Helper.GetAllVisibleWindows()
                    .Where(w => w.Title.ToUpperInvariant().Contains("SAVE PRINT OUTPUT AS") ||
                                w.Title.ToUpperInvariant().Contains("SPEICHERN UNTER")).ToList();

                if (saveDialogs.Any())
                {
                    IntPtr saveWin = saveDialogs[0].Handle;

                    // Immediate fresh SAP check right as the dialog appears
                    var (freshOrder, freshSrc) = GetOrderFromSapGui();
                    if (!string.IsNullOrEmpty(freshOrder))
                    {
                        CurrentOrderNo = freshOrder;
                        if (freshOrder != _lastReportedOrder)
                        {
                            _lastReportedOrder = freshOrder;
                            _onOrderDetected(freshOrder, freshSrc ?? "SAP Screen Control");
                        }
                    }

                    string orderNo = CurrentOrderNo.Trim();

                    // Fallback to manual Entry box on UI if SAP detection was empty
                    if ((string.IsNullOrEmpty(orderNo) || !orderNo.All(char.IsDigit)) && _manualOrderGetter != null)
                    {
                        try
                        {
                            string uiVal = (_manualOrderGetter() ?? "").Trim();
                            if (uiVal.Length >= 7 && uiVal.All(char.IsDigit))
                                orderNo = uiVal;
                        }
                        catch { }
                    }

                    if (string.IsNullOrEmpty(orderNo) || !orderNo.All(char.IsDigit))
                    {
                        _log("⚠️ Print detected, but could not detect Order No. Please type it in.");
                        Thread.Sleep(1500);
                        continue;
                    }

                    string targetDir = Path.GetFullPath(_targetDirGetter());
                    Directory.CreateDirectory(targetDir);
                    string filename = $"Production_Order_{orderNo}.pdf";
                    string targetFilePath = Path.Combine(targetDir, filename);

                    if (File.Exists(targetFilePath))
                    {
                        try { File.Delete(targetFilePath); } catch { }
                    }

                    _log($"Print Dialog Detected! Order: {orderNo}");
                    _log($"Saving to: {filename}");

                    Thread.Sleep(400);
                    Win32Helper.SetForegroundWindow(saveWin);
                    Thread.Sleep(400);

                    // Focus File name box (Alt+N), select all, and clear
                    Win32Helper.SendKeysWait("%n^a{BACKSPACE}");
                    Thread.Sleep(100);

                    // Copy normalized Windows path to clipboard and paste
                    _clipboardSetter(targetFilePath);
                    Thread.Sleep(200);
                    Win32Helper.SendKeysWait("^v");
                    Thread.Sleep(500);
                    Win32Helper.SendKeysWait("{ENTER}");
                    Thread.Sleep(600);

                    // If a 'Confirm Save As' overwrite prompt appears, press Alt+Y
                    var confirmDialogs = Win32Helper.GetAllVisibleWindows()
                        .Where(w => w.Title.ToUpperInvariant().Contains("CONFIRM SAVE AS")).ToList();
                    if (confirmDialogs.Any())
                    {
                        Win32Helper.SendKeysWait("%y");
                        Thread.Sleep(500);
                    }

                    // Wait for Save Print Output As dialog to close
                    bool dialogClosed = false;
                    for (int i = 0; i < 15; i++)
                    {
                        var stillOpen = Win32Helper.GetAllVisibleWindows()
                            .Where(w => w.Title.ToUpperInvariant().Contains("SAVE PRINT OUTPUT AS") ||
                                        w.Title.ToUpperInvariant().Contains("SPEICHERN UNTER")).ToList();
                        if (!stillOpen.Any())
                        {
                            dialogClosed = true;
                            break;
                        }
                        Thread.Sleep(400);
                    }

                    // Poll up to 6 seconds for Windows Print Spooler to finish writing the PDF
                    bool fileSaved = false;
                    if (dialogClosed)
                    {
                        for (int i = 0; i < 24; i++)
                        {
                            if (File.Exists(targetFilePath))
                            {
                                try
                                {
                                    if (new FileInfo(targetFilePath).Length > 0)
                                    {
                                        fileSaved = true;
                                        break;
                                    }
                                }
                                catch { }
                            }
                            Thread.Sleep(250);
                        }
                    }

                    if (fileSaved)
                        _log($"✅ Successfully saved:\n{targetFilePath}");
                    else
                        _log($"❌ Save did not complete for:\n{targetFilePath}");

                    Thread.Sleep(1000);
                }
                Thread.Sleep(400);
            }
        }
    }
}
