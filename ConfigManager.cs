using System;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace RickyLabelPrintApp
{
    public class AppSettings
    {
        [JsonPropertyName("printer_ip")]
        public string PrinterIp { get; set; } = "10.0.0.100";

        [JsonPropertyName("month_fd_path")]
        public string MonthFdPath { get; set; } = ""; // Empty = Use Embedded Excel inside .exe

        [JsonPropertyName("company_path")]
        public string CompanyPath { get; set; } = ""; // Empty = Use Embedded Excel inside .exe

        [JsonPropertyName("selected_printer")]
        public string SelectedPrinter { get; set; } = "ZDesigner ZD230-203dpi ZPL";

        [JsonPropertyName("selected_doc_printer")]
        public string SelectedDocPrinter { get; set; } = "SGP3-P-00006-RB-OMS03";

        [JsonPropertyName("sap_oms_device")]
        public string SapOmsDevice { get; set; } = "OMS";

        [JsonPropertyName("sap_countdown")]
        public int SapCountdown { get; set; } = 5;

        [JsonPropertyName("auto_download_oms")]
        public bool AutoDownloadOms { get; set; } = false;

        [JsonPropertyName("auto_refresh_pdfs")]
        public bool AutoRefreshPdfs { get; set; } = true;

        [JsonPropertyName("oms_outlook_folder")]
        public string OmsOutlookFolder { get; set; } = "SAP OMS Prints";

        [JsonPropertyName("oms_unread_only")]
        public bool OmsUnreadOnly { get; set; } = true;

        [JsonPropertyName("template_folder")]
        public string TemplateFolder { get; set; } = GetDefaultPath("Zebra Designer Template [PRN]");

        [JsonPropertyName("complete_dir")]
        public string CompleteDir { get; set; } = GetDefaultPath("SAP Production Order Print Complete");

        [JsonPropertyName("fail_dir")]
        public string FailDir { get; set; } = GetDefaultPath("PDF Parse Fail");

        [JsonPropertyName("target_dir")]
        public string TargetDir { get; set; } = @"\\bosch.com\Dfsrb\DfsSG\DIV\DC\DCSG\SHARED_FA\Workshop\DCL-LT\label-LT\LabelApp\Production Order";

        [JsonPropertyName("scanner_hardware_id")]
        public string ScannerHardwareId { get; set; } = "VID_0581&PID_0215";

        [JsonPropertyName("last_battery_text")]
        public string LastBatteryText { get; set; } = "";

        [JsonPropertyName("last_battery_check_time")]
        public DateTime? LastBatteryCheckTime { get; set; } = null;


        private static string GetDefaultPath(string subFolderName)
        {
            // 1. If running on your dev PC where this path exists, keep using it:
            string devBase = @"C:\Users\HUJ2SGP\Desktop\Ricky Label Printing Automation\Ricky Label Printing Automation C#";
            if (Directory.Exists(devBase))
            {
                return Path.Combine(devBase, subFolderName);
            }

            // 2. On any other PC, use the folder where RickyLabelPrintApp.exe is located:
            string exeDir = AppContext.BaseDirectory;
            return Path.Combine(exeDir, subFolderName);
        }
    }

    public class ConfigManager
    {
        private static readonly string CONFIG_FILE = Path.Combine(AppContext.BaseDirectory, "settings.json");

        public AppSettings Config { get; private set; }

        public ConfigManager()
        {
            Config = LoadConfig();
            EnsureDirectories();
        }

        public AppSettings LoadConfig()
        {
            if (File.Exists(CONFIG_FILE))
            {
                try
                {
                    string json = File.ReadAllText(CONFIG_FILE);
                    var loaded = JsonSerializer.Deserialize<AppSettings>(json) ?? new AppSettings();

                    // Validate loaded paths in case settings.json was copied from another PC
                    loaded.TargetDir = ValidateOrFallback(loaded.TargetDir, "SAP Production Order");
                    loaded.CompleteDir = ValidateOrFallback(loaded.CompleteDir, "SAP Production Order Print Complete");
                    loaded.FailDir = ValidateOrFallback(loaded.FailDir, "PDF Parse Fail");
                    loaded.TemplateFolder = ValidateOrFallback(loaded.TemplateFolder, "Zebra Designer Template [PRN]");

                    return loaded;
                }
                catch { }
            }
            return new AppSettings();
        }

        private string ValidateOrFallback(string configuredPath, string defaultSubFolder)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(configuredPath))
                {
                    // Check if the user profile or parent directory is accessible
                    Directory.CreateDirectory(configuredPath);
                    return configuredPath;
                }
            }
            catch
            {
                // Fallback to local folder next to .exe if path belongs to another PC's user profile
            }
            return Path.Combine(AppContext.BaseDirectory, defaultSubFolder);
        }

        public void SaveConfig()
        {
            try
            {
                var options = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(Config, options);
                File.WriteAllText(CONFIG_FILE, json);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving config: {ex.Message}");
            }
        }

        public void EnsureDirectories()
        {
            try { Directory.CreateDirectory(GetTargetDir()); } catch { }
            try { Directory.CreateDirectory(GetCompleteDir()); } catch { }
            try { Directory.CreateDirectory(GetFailDir()); } catch { }
            try { Directory.CreateDirectory(GetTemplateDir()); } catch { }
        }

        public string GetTargetDir() => Path.GetFullPath(Config.TargetDir);
        public void SetTargetDir(string path) { Config.TargetDir = Path.GetFullPath(path); SaveConfig(); }

        public string GetCompleteDir() => Path.GetFullPath(Config.CompleteDir);
        public void SetCompleteDir(string path) { Config.CompleteDir = Path.GetFullPath(path); SaveConfig(); }

        public string GetFailDir() => Path.GetFullPath(Config.FailDir);
        public void SetFailDir(string path) { Config.FailDir = Path.GetFullPath(path); SaveConfig(); }

        public string GetTemplateDir() => Path.GetFullPath(Config.TemplateFolder);
        public void SetTemplateDir(string path) { Config.TemplateFolder = Path.GetFullPath(path); SaveConfig(); }

        public string GetSelectedPrinter() => Config.SelectedPrinter ?? "";
        public void SetSelectedPrinter(string name) { Config.SelectedPrinter = name; SaveConfig(); }

        public string GetSelectedDocPrinter() => Config.SelectedDocPrinter ?? "";
        public void SetSelectedDocPrinter(string name) { Config.SelectedDocPrinter = name; SaveConfig(); }

        public int GetSapCountdown() => Config.SapCountdown > 0 ? Config.SapCountdown : 3;
        public void SetSapCountdown(int seconds) { Config.SapCountdown = seconds; SaveConfig(); }

        // ---> ADDED HERE: SAP OMS Output Device Getter & Setter <---
        public string GetSapOmsDevice() => string.IsNullOrWhiteSpace(Config.SapOmsDevice) ? "OMS" : Config.SapOmsDevice;
        public void SetSapOmsDevice(string device) { Config.SapOmsDevice = device?.Trim() ?? ""; SaveConfig(); }
    }
}
