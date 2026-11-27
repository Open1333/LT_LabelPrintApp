using System;
using Microsoft.Win32;

namespace RickyLabelPrintApp
{
    public static class UsbScannerMonitor
    {
        public static DateTime? LastScanTime { get; private set; }
        public static string LastScannedText { get; private set; } = "";

        public static string LastBatteryText { get; private set; } = "";
        public static DateTime? LastBatteryCheckTime { get; private set; }

        public static void RecordScan(string text)
        {
            LastScanTime = DateTime.Now;
            LastScannedText = text.Trim();
        }

        public static void RecordBattery(string text)
        {
            LastBatteryText = text.Trim();
            LastBatteryCheckTime = DateTime.Now;
        }

        public static bool IsReceiverConnected(string hardwareId)
        {
            if (string.IsNullOrWhiteSpace(hardwareId) || hardwareId.Contains("XXXX"))
                return false;

            try
            {
                using var enumKey = Registry.LocalMachine.OpenSubKey(@"SYSTEM\CurrentControlSet\Services\HidUsb\Enum");
                if (enumKey != null)
                {
                    foreach (string valueName in enumKey.GetValueNames())
                    {
                        string? val = enumKey.GetValue(valueName)?.ToString();
                        if (!string.IsNullOrEmpty(val) &&
                            val.Contains(hardwareId, StringComparison.OrdinalIgnoreCase))
                        {
                            return true;
                        }
                    }
                }

                // Fallback: check usbccgp (USB Composite Device)
                using var ccgpKey = Registry.LocalMachine.OpenSubKey(@"SYSTEM\CurrentControlSet\Services\usbccgp\Enum");
                if (ccgpKey != null)
                {
                    foreach (string valueName in ccgpKey.GetValueNames())
                    {
                        string? val = ccgpKey.GetValue(valueName)?.ToString();
                        if (!string.IsNullOrEmpty(val) &&
                            val.Contains(hardwareId, StringComparison.OrdinalIgnoreCase))
                        {
                            return true;
                        }
                    }
                }

                return false;
            }
            catch
            {
                return false;
            }
        }
    }
}
