using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;

namespace RickyLabelPrintApp
{
    public class ScannerHealthForm : Form
    {
        private readonly ConfigManager _config;
        private readonly Label _lblStatus;
        private readonly Label _lblLastScan;
        private readonly TextBox _txtHwId;
        private readonly System.Windows.Forms.Timer _timer;

        public ScannerHealthForm(ConfigManager config)
        {
            _config = config;

            Text = "Barcode Scanner Health";
            Size = new Size(460, 450);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Segoe UI", 9.5f);

            _lblStatus = new Label
            {
                Location = new Point(20, 18),
                AutoSize = true,
                Font = new Font("Segoe UI", 11f, FontStyle.Bold),
                Text = "USB Receiver: Checking..."
            };

            var lblHwId = new Label
            {
                Location = new Point(20, 56),
                AutoSize = true,
                UseMnemonic = false,
                Text = "USB Receiver Hardware ID (VID_XXXX&PID_XXXX):"
            };

            _txtHwId = new TextBox
            {
                Location = new Point(20, 80),
                Width = 270,
                Text = _config.Config.ScannerHardwareId
            };

            var btnSave = new Button
            {
                Location = new Point(300, 78),
                AutoSize = true,
                MinimumSize = new Size(115, 28),
                UseMnemonic = false,
                Text = "Save & Check"
            };

            _lblLastScan = new Label
            {
                Location = new Point(20, 122),
                AutoSize = true,
                Text = UsbScannerMonitor.LastScanTime.HasValue
                    ? $"Last Scan: {UsbScannerMonitor.LastScanTime:HH:mm:ss} ({UsbScannerMonitor.LastScannedText})"
                    : "Last Scan: None yet"
            };

            var lblBatteryQr = new Label
            {
                Location = new Point(20, 155),
                AutoSize = true,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Text = "Scan to check Battery Level:"
            };

            var pbBatteryQr = new PictureBox
            {
                Location = new Point(147, 180),
                Size = new Size(150, 150),
                SizeMode = PictureBoxSizeMode.Zoom,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White
            };

            LoadBatteryQrImage(pbBatteryQr, lblBatteryQr);

            var lblTest = new Label
            {
                Location = new Point(20, 342),
                AutoSize = true,
                Text = "Test Scan Box (scan any barcode):"
            };

            var txtTestScan = new TextBox
            {
                Location = new Point(20, 366),
                Width = 395
            };
            txtTestScan.KeyDown += (_, e) =>
            {
                if (e.KeyCode == Keys.Enter && !string.IsNullOrWhiteSpace(txtTestScan.Text))
                {
                    string scanned = txtTestScan.Text.Trim();
                    UsbScannerMonitor.RecordScan(scanned);
                    UsbScannerMonitor.RecordBattery(scanned);

                    _config.Config.LastBatteryText = scanned;
                    _config.Config.LastBatteryCheckTime = DateTime.Now;
                    _config.SaveConfig();

                    _lblLastScan.Text = $"Last Scan: {UsbScannerMonitor.LastScanTime:HH:mm:ss} ({UsbScannerMonitor.LastScannedText})";
                    txtTestScan.Clear();
                    e.SuppressKeyPress = true;
                }
            };

            btnSave.Click += (_, _) =>
            {
                _config.Config.ScannerHardwareId = _txtHwId.Text.Trim();
                _config.SaveConfig();
                RefreshStatus();
                txtTestScan.Focus();
            };

            Controls.AddRange(new Control[]
            {
                _lblStatus, lblHwId, _txtHwId, btnSave, _lblLastScan,
                lblBatteryQr, pbBatteryQr, lblTest, txtTestScan
            });

            _timer = new System.Windows.Forms.Timer { Interval = 2500 };
            _timer.Tick += (_, _) => RefreshStatus();
            _timer.Start();

            FormClosed += (_, _) => _timer.Dispose();
            RefreshStatus();

            Shown += (_, _) => txtTestScan.Focus();
        }

        private static void LoadBatteryQrImage(PictureBox pb, Label lblStatus)
        {
            var asm = Assembly.GetExecutingAssembly();
            var allResources = asm.GetManifestResourceNames();

            string? resName = allResources.FirstOrDefault(n =>
                n.EndsWith("battery_reserve_qr.png", StringComparison.OrdinalIgnoreCase) ||
                n.EndsWith("battery_reserve_qr.jpg", StringComparison.OrdinalIgnoreCase) ||
                n.Contains("battery", StringComparison.OrdinalIgnoreCase) ||
                n.Contains("qr", StringComparison.OrdinalIgnoreCase));

            if (resName != null)
            {
                using var stream = asm.GetManifestResourceStream(resName);
                if (stream != null)
                {
                    using var tmp = Image.FromStream(stream);
                    pb.Image = new Bitmap(tmp);
                    return;
                }
            }

            string[] candidates =
            {
                Path.Combine(AppContext.BaseDirectory, "battery_reserve_qr.png"),
                Path.Combine(AppContext.BaseDirectory, "battery_reserve_qr.jpg")
            };

            foreach (string path in candidates)
            {
                if (File.Exists(path))
                {
                    using var tmp = Image.FromFile(path);
                    pb.Image = new Bitmap(tmp);
                    return;
                }
            }

            lblStatus.ForeColor = Color.Red;
            lblStatus.Text = $"QR image not found! Check Build Action = Embedded resource (Found {allResources.Length} resources)";
        }

        private void RefreshStatus()
        {
            bool connected = UsbScannerMonitor.IsReceiverConnected(_config.Config.ScannerHardwareId);
            if (connected)
            {
                _lblStatus.Text = "USB Receiver: Connected ✅";
                _lblStatus.ForeColor = Color.Green;
            }
            else
            {
                _lblStatus.Text = "USB Receiver: Disconnected ❌";
                _lblStatus.ForeColor = Color.Red;
            }
        }
    }
}
