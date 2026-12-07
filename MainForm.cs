using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Windows.Forms;
using DocumentFormat.OpenXml.EMMA;

namespace RickyLabelPrintApp
{
    public class MainForm : Form
    {
        private readonly ConfigManager _cfg;
        private readonly ExcelLookupService _lookup;

        private string _currentPdfPath = "";
        private string _currentMailEntryId = "";
        private string _templateType = "Auto-detecting...";
        private bool _isLoadingPdfFields = false;
        private System.Windows.Forms.Timer? _fieldSaveDebounceTimer;

        // Tab 1 UI Controls: Label Printing & PDF
        private Button btnAutoRefreshToggle = null!, btnOpenPdf = null!, btnReportBug = null!, btnSettings = null!;
        private Label lblPrintFolderStatus = null!;
        private Label _lblPrintTabScannerStatus = null!;
        private Button _btnScannerHealth = null!;
        private System.Windows.Forms.Timer _scannerTimer = null!;
        private Label lblPdfStatus = null!, lblFdMonth = null!, lblPrintStatus = null!;
        private TextBox txtProdOrder = null!, txtMatNo = null!, txtSalesOrder = null!, txtItemNo = null!;
        private TextBox txtCustomerShort = null!, txtCustomerPo = null!, txtCustMat = null!, txtCustJob = null!;
        private TextBox txtBsSize = null!, txtBsLength = null!;
        private TextBox txtRunnerBlk = null!, txtRailLength = null!, txtT1Length = null!;
        private Label lblBsSize = null!, lblBsLength = null!, lblRunnerBlk = null!, lblRailLength = null!, lblT1Length = null!;
        private CheckBox chkUseCln = null!;
        private TextBox txtClnText = null!, txtPrintCopies = null!, txtOrderQty = null!;
        private ComboBox cmbZebraPrinter = null!, cmbDocPrinter = null!;
        private DataGridView dgvSavedPdfs = null!;
        private TextBox txtSearchPdf = null!;

        // Tab 2 UI Controls: Batch SAP CO03 -> OMS Email
        private SAPBatchProcessor _sapBatch = null!;
        private DataGridView dgvBatchOrders = null!;
        private TextBox txtBatchLog = null!, txtSearchBatchOrder = null!;
        private NumericUpDown numCountdown = null!;
        private CheckBox chkSkipCrtd = null!;
        private Button btnLoadExcelBatch = null!, btnStartBatchOms = null!, btnStopBatchOms = null!;
        private Label lblBatchFile = null!, lblBatchBanner = null!;
        private bool _isRestoringBatchState = false;

        // Tab 3 UI Controls: SAP OMS Prints Email -> PDF Auto-Saver
        private DataGridView dgvOmsSaved = null!;
        private TextBox txtOutlookSubfolder = null!, txtOmsLog = null!;
        private CheckBox chkMarkAsRead = null!;
        private Label lblOmsSaveDir = null!, lblOmsWatchBanner = null!;
        private Button btnToggleOmsWatch = null!, btnScanOmsNow = null!;
        private System.Windows.Forms.Timer _omsWatchTimer = null!;
        private bool _isScanningOmsFolder = false;
        private HashSet<string> _savedOmsMailIds = new(StringComparer.OrdinalIgnoreCase);
        private Label lblOmsFolderStatus = null!;

        // Admin / Operator Auth & Inactivity Auto-Logout Controls
        private const string ADMIN_PASSWORD = "admin";
        private const int ADMIN_IDLE_TIMEOUT_SECONDS = 900; // 15 minutes
        private bool _isAdmin = false;
        private DateTime _lastUserActivity = DateTime.Now;
        private System.Windows.Forms.Timer _adminIdleTimer = null!;
        private TabControl _mainTabControl = null!;
        private TabPage _tabLabel = null!, _tabBatchOms = null!, _tabOmsSaver = null!, _tabAnalytics = null!;
        private Label _lblStatUniqueAll = null!, _lblStatHoursSaved = null!, _lblStatTotalPrints = null!, _lblStatReprints = null!;
        private ComboBox _cmbAnalyticsRange = null!, _cmbAnalyticsGroup = null!, _cmbAnalyticsTemplate = null!;
        private DateTimePicker _dtAnalyticsFrom = null!, _dtAnalyticsTo = null!;
        private TextBox _txtAnalyticsSearch = null!;
        private Label _lblActiveBarFilter = null!;
        private Button _btnClearBarFilter = null!;
        private Panel _pnlAnalyticsChart = null!;
        private DataGridView _dgvAnalyticsHistory = null!;
        private readonly ToolTip _analyticsTip = new();

        private List<PrintLogEntry> _allAnalyticsEntries = new();
        private List<AnalyticsChartBucket> _analyticsBuckets = new();
        private List<AnalyticsHistoryRow> _currentAnalyticsRows = new();
        private List<Rectangle> _analyticsBarRects = new();
        private int _hoveredBarIndex = -1;
        private AnalyticsChartBucket? _selectedBarBucket = null;
        private bool _isUpdatingAnalyticsFilters = false;
        private Label _lblUserRoleBadge = null!;
        private Button _btnAuthToggle = null!;

        // Floating overlay window controls
        private FloatingOverlayForm? _batchOverlay;
        private Label? _lblOverlayProgress;
        private Label? _lblOverlayAction;

        private System.Windows.Forms.Timer? _updateTimer;
        private const string PublishManifestPath = @"\\bosch.com\Dfsrb\DfsSG\DIV\DC\DCSG\SHARED_FA\Workshop\DCL-LT\label-LT\LabelApp\Publish\RickyLabelPrintApp.application";
        private void StartAutoUpdateCheck()
        {
            _updateTimer = new System.Windows.Forms.Timer { Interval = 60 * 1000 }; // Check every 60s
            _updateTimer.Tick += async (s, e) => await CheckForNetworkUpdateAsync();
            _updateTimer.Start();

            // Also run an initial check 5 seconds after startup
            _ = Task.Run(async () =>
            {
                await Task.Delay(5000);
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke(new Action(async () => await CheckForNetworkUpdateAsync()));
            });
        }

        private async Task CheckForNetworkUpdateAsync()
        {
            try
            {
                if (Debugger.IsAttached) return;

                // Never interrupt an active SAP Batch Automation run
                if (_sapBatch != null && _sapBatch.IsRunning) return;

                string? envVer = Environment.GetEnvironmentVariable("ClickOnce_CurrentVersion");
                var asmVer = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
                string currentVerStr = !string.IsNullOrWhiteSpace(envVer)
                    ? envVer
                    : (asmVer != null ? $"{asmVer.Major}.{asmVer.Minor}.{asmVer.Build}.{asmVer.Revision}" : "1.0.0.0");

                if (!File.Exists(PublishManifestPath))
                    return;

                string xml = await File.ReadAllTextAsync(PublishManifestPath);
                var doc = System.Xml.Linq.XDocument.Parse(xml);

                // Read the deployment <assemblyIdentity> version from the .application manifest
                string? serverVerStr = doc.Descendants()
                    .FirstOrDefault(x => x.Name.LocalName == "assemblyIdentity")
                    ?.Attribute("version")?.Value;

                if (Version.TryParse(currentVerStr, out var currentVer) &&
                    Version.TryParse(serverVerStr, out var serverVer) &&
                    serverVer > currentVer)
                {
                    _updateTimer?.Stop();

                    // Flush any unsaved field edits before closing
                    if (_fieldSaveDebounceTimer != null && _fieldSaveDebounceTimer.Enabled)
                    {
                        _fieldSaveDebounceTimer.Stop();
                        SaveCurrentFieldsToNetwork();
                    }
                    SaveBatchState();

                    // Wait 2 seconds in a detached shell so this process exits completely
                    // before ClickOnce launches the updated version (prevents file-lock/cache issues)
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "cmd.exe",
                        Arguments = $"/c timeout /t 2 /nobreak >nul & start \"\" \"{PublishManifestPath}\"",
                        CreateNoWindow = true,
                        UseShellExecute = false
                    });

                    Environment.Exit(0);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Auto-update check failed: {ex.Message}");
            }
        }
        public MainForm()
        {
            KeyPreview = true;

            string? clickOnceVer = Environment.GetEnvironmentVariable("ClickOnce_CurrentVersion");
            var asmVer = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
            string appVersion = !string.IsNullOrEmpty(clickOnceVer)
                ? clickOnceVer
                : (asmVer != null ? $"{asmVer.Major}.{asmVer.Minor}.{asmVer.Build}.{asmVer.Revision}" : "1.0.0.0");
            Text = $"SAP Production Order Label Generator - v{appVersion}";
            StartAutoUpdateCheck();

            try { Icon = new Icon(Path.Combine(AppContext.BaseDirectory, "logo.ico")); } catch { }

            Size = new Size(1080, 920);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);

            _cfg = new ConfigManager();
            _lookup = new ExcelLookupService();

            FormClosing += (s, e) =>
            {
                if (_fieldSaveDebounceTimer != null && _fieldSaveDebounceTimer.Enabled)
                {
                    _fieldSaveDebounceTimer.Stop();
                    SaveCurrentFieldsToNetwork();
                }
                if (_sapBatch != null && _sapBatch.IsRunning)
                    _sapBatch.RequestStop();
                _omsWatchTimer?.Stop(); _adminIdleTimer?.Stop();
                _scannerTimer?.Stop();
                _pdfRefreshDebounceTimer?.Stop();
                _pdfFolderWatcher?.Dispose();
                CloseBatchOverlay();
                SaveBatchState();
            };

            RunWithLoading("Starting application and loading configurations...", () =>
            {
                BuildUi();
                ApplySavedConfigs();
                UpdateFdDisplay();
            });

            Shown += (s, e) =>
            {
                ActiveControl = txtSearchPdf;
                txtSearchPdf?.Focus();

                // Restore persistent Auto-Download state on startup!
                if (_cfg.Config.AutoDownloadOms && !_omsWatchTimer.Enabled)
                {
                    ToggleOmsWatcher();
                }
            };
        }

        private static void RenameOldShortcut()
        {
            try
            {
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                string oldLink = Path.Combine(desktop, "RickyLabelPrintApp.appref-ms");
                string newLink = Path.Combine(desktop, "Your New App Name.appref-ms"); // <-- change this
                if (File.Exists(oldLink) && !File.Exists(newLink))
                    File.Move(oldLink, newLink);
            }
            catch { }
        }

        private readonly System.Text.StringBuilder _scanBuffer = new();
        private DateTime _lastScanKeyTime = DateTime.MinValue;

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            // Only intercept on the Print Labels tab when focus is NOT already in txtSearchPdf
            if (_mainTabControl?.SelectedTab == _tabLabel &&
                txtSearchPdf != null &&
                !txtSearchPdf.Focused)
            {
                double msSinceLast = (DateTime.Now - _lastScanKeyTime).TotalMilliseconds;

                if (keyData == Keys.Enter && _scanBuffer.Length >= 6 && msSinceLast <= 80)
                {
                    string scanned = _scanBuffer.ToString();
                    _scanBuffer.Clear();

                    // Remove the scanned characters if they leaked into another TextBox
                    if (ActiveControl is TextBox tb && tb.Text.EndsWith(scanned))
                        tb.Text = tb.Text[..^scanned.Length];

                    txtSearchPdf.Focus();
                    txtSearchPdf.Text = scanned;
                    ApplyPdfSearchFilter();
                    txtSearchPdf.SelectAll();
                    return true;
                }

                char ch = (char)(keyData & Keys.KeyCode);
                if (char.IsLetterOrDigit(ch))
                {
                    if (msSinceLast > 50)
                        _scanBuffer.Clear();

                    _scanBuffer.Append(ch);
                    _lastScanKeyTime = DateTime.Now;
                }
                else
                {
                    _scanBuffer.Clear();
                }
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        // =====================================================================
        // LOADING WINDOW HELPER
        // =====================================================================
        private void RunWithLoading(string message, Action work)
        {
            using var splash = new Form
            {
                Text = "Loading...",
                Size = new Size(420, 135),
                StartPosition = Visible ? FormStartPosition.CenterParent : FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                ControlBox = false,
                TopMost = true,
                BackColor = Color.White,
                Font = new Font("Segoe UI", 9.5f)
            };

            var lbl = new Label
            {
                Text = message,
                Dock = DockStyle.Top,
                Height = 55,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 81, 50)
            };

            var bar = new ProgressBar
            {
                Style = ProgressBarStyle.Marquee,
                MarqueeAnimationSpeed = 25,
                Dock = DockStyle.Bottom,
                Height = 22
            };

            var container = new Panel { Dock = DockStyle.Fill, Padding = new Padding(20, 12, 20, 18) };
            container.Controls.Add(lbl);
            container.Controls.Add(bar);
            splash.Controls.Add(container);

            splash.Show();
            splash.Refresh();
            Application.DoEvents();

            try
            {
                work();
            }
            finally
            {
                splash.Close();
            }
        }

        private string GetCleanTargetDir()
        {
            string dir = Path.GetFullPath(_cfg.GetTargetDir());
            Directory.CreateDirectory(dir);
            return dir;
        }

        private void ApplySavedConfigs()
        {
            if (!string.IsNullOrWhiteSpace(_cfg.Config.MonthFdPath) && File.Exists(_cfg.Config.MonthFdPath))
                _lookup.LoadMonthFd(_cfg.Config.MonthFdPath);
            else
                _lookup.LoadEmbeddedMonthFd();

            if (!string.IsNullOrWhiteSpace(_cfg.Config.CompanyPath) && File.Exists(_cfg.Config.CompanyPath))
                _lookup.LoadCompanyShort(_cfg.Config.CompanyPath);
            else
                _lookup.LoadEmbeddedCompany();
        }

        private void UpdateFdDisplay()
        {
            lblFdMonth.Text = _lookup.GetCurrentFdMonth();
        }

        private void BuildUi()
        {
            // Track mouse/keyboard activity anywhere in the app to reset Admin inactivity timer
            Application.AddMessageFilter(new UserActivityMessageFilter(() => _lastUserActivity = DateTime.Now));

            _adminIdleTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            _adminIdleTimer.Tick += (s, e) => CheckAdminInactivity();

            var rootLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Margin = new Padding(0),
                Padding = new Padding(0)
            };
            rootLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            rootLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 44f)); // Row 0: User Status & Admin Login Bar
            rootLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // Row 1: Main TabControl

            // Top User Role & Login Header Bar
            var authHeader = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(241, 245, 249),
                ColumnCount = 2,
                RowCount = 1,
                Padding = new Padding(12, 4, 12, 4),
                Margin = new Padding(0)
            };
            authHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            authHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            authHeader.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            _lblUserRoleBadge = new Label
            {
                Text = "👤 User Status: Operator",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85),
                BackColor = Color.FromArgb(226, 232, 240),
                Padding = new Padding(10, 4, 10, 4),
                Margin = new Padding(0)
            };

            _btnAuthToggle = new Button
            {
                Text = "🔐 Admin Login",
                AutoSize = true,
                MinimumSize = new Size(140, 32),
                Anchor = AnchorStyles.Right,
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(10, 0, 10, 0),
                Margin = new Padding(0)
            };
            _btnAuthToggle.FlatAppearance.BorderSize = 0;
            _btnAuthToggle.Click += (s, e) => ToggleAdminLogin();

            authHeader.Controls.Add(_lblUserRoleBadge, 0, 0);
            authHeader.Controls.Add(_btnAuthToggle, 1, 0);
            rootLayout.Controls.Add(authHeader, 0, 0);

            // Main Tabs
            _mainTabControl = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.5f),
                Padding = new Point(14, 6)
            };

            _tabLabel = new TabPage("🏷️ Print Labels")
            {
                Padding = new Padding(12),
                BackColor = SystemColors.Control
            };

            _tabBatchOms = new TabPage("📤 Export Orders from SAP")
            {
                Padding = new Padding(12),
                BackColor = SystemColors.Control
            };

            _tabOmsSaver = new TabPage("📥 Download PDFs from Email")
            {
                Padding = new Padding(12),
                BackColor = SystemColors.Control
            };

            BuildLabelView(_tabLabel);
            BuildBatchOmsTab(_tabBatchOms);
            BuildOmsEmailSaverTab(_tabOmsSaver);
            _tabAnalytics = new TabPage("📊 Analytics & Savings")
            {
                Padding = new Padding(12),
                BackColor = SystemColors.Control
            };
            BuildAnalyticsTab(_tabAnalytics);

            // Start in Operator mode (only Print Labels tab shown)
            _mainTabControl.TabPages.Add(_tabLabel);

            _mainTabControl.SelectedIndexChanged += (s, e) =>
            {
                if (_mainTabControl.SelectedTab == _tabLabel)
                    RefreshSavedPdfTable();
                if (_mainTabControl.SelectedTab == _tabAnalytics)
                    RefreshAnalyticsTab();
            };

            rootLayout.Controls.Add(_mainTabControl, 0, 1);
            Controls.Add(rootLayout);

            ApplyUserRoleUi();
            RefreshSavedPdfTable(); // <-- Add this line so Operator sees Release Dates on startup
        }

        private sealed class UserActivityMessageFilter : IMessageFilter
        {
            private readonly Action _onActivity;
            public UserActivityMessageFilter(Action onActivity) => _onActivity = onActivity;

            public bool PreFilterMessage(ref Message m)
            {
                // Reset ONLY on real user actions inside this app:
                // Left/Right/Middle Click (0x0201, 0x0204, 0x0207), Scroll Wheel (0x020A), Key Press (0x0100, 0x0104)
                // Moving the mouse cursor (0x0200) is ignored!
                if (m.Msg == 0x0201 || m.Msg == 0x0204 || m.Msg == 0x0207 ||
                    m.Msg == 0x020A || m.Msg == 0x0100 || m.Msg == 0x0104)
                {
                    _onActivity();
                }
                return false;
            }
        }

        private void ToggleAdminLogin()
        {
            if (_isAdmin)
            {
                SetAdminMode(false, "Logged out to Operator mode.");
                return;
            }

            // Show clean Password Prompt Dialog
            using var loginWin = new Form
            {
                Text = "Admin Login",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(370, 0),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Segoe UI", 9.5f)
            };

            var dlgGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(18, 14, 18, 16),
                ColumnCount = 1,
                RowCount = 4
            };
            dlgGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            var lblPrompt = new Label
            {
                Text = "🔑 Enter Admin Password:",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, 8)
            };

            var txtPass = new TextBox
            {
                Dock = DockStyle.Fill,
                UseSystemPasswordChar = true,
                Margin = new Padding(0, 0, 0, 6)
            };

            var lblErr = new Label
            {
                Text = "",
                AutoSize = true,
                ForeColor = Color.FromArgb(180, 30, 40),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, 8)
            };

            var btnRow = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };

            var btnLogin = new Button
            {
                Text = "Unlock Admin",
                AutoSize = true,
                MinimumSize = new Size(130, 34),
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 8, 0)
            };
            btnLogin.FlatAppearance.BorderSize = 0;

            var btnCancel = new Button
            {
                Text = "Cancel",
                Size = new Size(90, 34),
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(0)
            };

            btnLogin.Click += (s, e) =>
            {
                if (txtPass.Text == ADMIN_PASSWORD)
                {
                    loginWin.DialogResult = DialogResult.OK;
                    loginWin.Close();
                }
                else
                {
                    lblErr.Text = "❌ Incorrect password. Please try again.";
                    txtPass.SelectAll();
                    txtPass.Focus();
                }
            };

            btnRow.Controls.AddRange(new Control[] { btnLogin, btnCancel });
            dlgGrid.Controls.Add(lblPrompt, 0, 0);
            dlgGrid.Controls.Add(txtPass, 0, 1);
            dlgGrid.Controls.Add(lblErr, 0, 2);
            dlgGrid.Controls.Add(btnRow, 0, 3);

            loginWin.Controls.Add(dlgGrid);
            loginWin.AcceptButton = btnLogin;
            loginWin.CancelButton = btnCancel;
            loginWin.Shown += (s, e) => txtPass.Focus();

            if (loginWin.ShowDialog(this) == DialogResult.OK)
            {
                SetAdminMode(true, "✅ Logged in as Admin.");
            }
        }

        private void SetAdminMode(bool enableAdmin, string? statusMsg = null)
        {
            _isAdmin = enableAdmin;
            _lastUserActivity = DateTime.Now;

            ApplyUserRoleUi();

            if (!string.IsNullOrEmpty(statusMsg))
                ShowStatus(statusMsg);
        }

        private void ApplyUserRoleUi()
        {
            _mainTabControl.SuspendLayout();

            if (_isAdmin)
            {
                if (!_mainTabControl.TabPages.Contains(_tabBatchOms))
                    _mainTabControl.TabPages.Add(_tabBatchOms);
                if (!_mainTabControl.TabPages.Contains(_tabOmsSaver))
                    _mainTabControl.TabPages.Add(_tabOmsSaver);
                if (!_mainTabControl.TabPages.Contains(_tabAnalytics))
                    _mainTabControl.TabPages.Add(_tabAnalytics);

                _lblUserRoleBadge.Text = "🛡️ User Status: Admin (Active)";
                _lblUserRoleBadge.BackColor = Color.FromArgb(209, 231, 221);
                _lblUserRoleBadge.ForeColor = Color.FromArgb(15, 81, 50);
                _btnAuthToggle.Text = "🚪 Logout (Switch to Operator)";
                _btnAuthToggle.BackColor = Color.FromArgb(220, 53, 69);
            }
            else
            {
                // Switch back to Print Labels tab and hide the Admin tabs
                _mainTabControl.SelectedTab = _tabLabel;
                if (_mainTabControl.TabPages.Contains(_tabBatchOms))
                    _mainTabControl.TabPages.Remove(_tabBatchOms);
                if (_mainTabControl.TabPages.Contains(_tabOmsSaver))
                    _mainTabControl.TabPages.Remove(_tabOmsSaver);
                if (_mainTabControl.TabPages.Contains(_tabAnalytics))
                    _mainTabControl.TabPages.Remove(_tabAnalytics);

                _lblUserRoleBadge.Text = "👤 User Status: Operator";
                _lblUserRoleBadge.BackColor = Color.FromArgb(226, 232, 240);
                _lblUserRoleBadge.ForeColor = Color.FromArgb(51, 65, 85);
                _btnAuthToggle.Text = "🔐 Admin Login";
                _btnAuthToggle.BackColor = Color.FromArgb(13, 110, 253);
                txtSearchPdf?.Focus();
            }

            if (btnSettings != null)
                btnSettings.Enabled = _isAdmin;

            _mainTabControl.ResumeLayout();
        }
        private void CheckAdminInactivity()
        {
            if (!_isAdmin) return;

            // Never auto-logout while SAP Batch Printing is actively running!
            if (_sapBatch != null && _sapBatch.IsRunning)
            {
                _lastUserActivity = DateTime.Now;
                _lblUserRoleBadge.Text = "🛡️ User Status: Admin (SAP Batch Running)";
                return;
            }

            double elapsedSec = (DateTime.Now - _lastUserActivity).TotalSeconds;
            int remainingSec = Math.Max(0, ADMIN_IDLE_TIMEOUT_SECONDS - (int)elapsedSec);

            if (remainingSec <= 0)
            {
                SetAdminMode(false, "🔒 Admin session timed out due to inactivity — switched back to Operator.");
            }
            else
            {
                var ts = TimeSpan.FromSeconds(remainingSec);
                _lblUserRoleBadge.Text = $"🛡️ User Status: Admin  (Auto-logout in {ts:mm\\:ss})";
            }
        }


        // ===============================================B======================
        // TAB 1: LABEL PRINTING & FORM
        // =====================================================================
        private void BuildLabelView(Control parent)
        {
            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                Padding = new Padding(2)
            };
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 42f));  // Row 0: Clean Top Action Toolbar (never overlaps!)
            mainLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 1: Template Badge (Left) + Scanner, Folder Status & FD Month (Right)
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));  // Row 2: Left PDF Table (42%) + Right Form Card (58%)
            mainLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 3: Side-by-Side Zebra Printing (Left) + PDF Printing (Right)
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30f));  // Row 4: Bottom Status Banner
            parent.Controls.Add(mainLayout);

            // =================================================================
            // ROW 0: CLEAN TOP TOOLBAR (ZERO CLIPPING)
            // =================================================================
            var topBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0)
            };
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            topBar.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            var leftBtnFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(0),
                Padding = new Padding(0, 2, 0, 0)
            };

            bool isAutoOn = _cfg.Config.AutoRefreshPdfs;
            btnAutoRefreshToggle = new Button
            {
                Text = isAutoOn ? "🟢 Auto-Refresh: ON" : "⏸️ Auto-Refresh: OFF",
                AutoSize = true,
                MinimumSize = new Size(0, 34),
                BackColor = isAutoOn ? Color.FromArgb(209, 231, 221) : Color.FromArgb(241, 245, 249),
                ForeColor = isAutoOn ? Color.FromArgb(15, 81, 50) : Color.FromArgb(51, 65, 85),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(8, 0, 8, 0),
                Margin = new Padding(0, 0, 6, 0)
            };
            btnAutoRefreshToggle.FlatAppearance.BorderColor = isAutoOn ? Color.FromArgb(163, 207, 187) : Color.FromArgb(203, 213, 225);
            btnAutoRefreshToggle.Click += (s, e) => TogglePdfAutoRefresh();

            var btnOpenPdfFolder = new Button
            {
                Text = "📂 Open PDF Folder",
                AutoSize = true,
                MinimumSize = new Size(0, 34),
                BackColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(6, 0, 6, 0),
                Margin = new Padding(0, 0, 6, 0)
            };
            btnOpenPdfFolder.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnOpenPdfFolder.Click += (s, e) =>
            {
                string targetDir = GetCleanTargetDir();
                string? selectedPdfPath = !string.IsNullOrWhiteSpace(_currentPdfPath) && File.Exists(_currentPdfPath)
                    ? _currentPdfPath
                    : null;
                if (selectedPdfPath == null)
                {
                    string selectedProdOrder = txtProdOrder.Text.Trim();
                    if (!string.IsNullOrWhiteSpace(selectedProdOrder) && !string.IsNullOrWhiteSpace(targetDir))
                    {
                        string fileName = selectedProdOrder.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)
                            ? selectedProdOrder
                            : $"{selectedProdOrder}.pdf";
                        string candidatePath = Path.Combine(targetDir, fileName);
                        if (File.Exists(candidatePath))
                        {
                            selectedPdfPath = candidatePath;
                        }
                        else if (Directory.Exists(targetDir))
                        {
                            selectedPdfPath = Directory
                                .EnumerateFiles(targetDir, $"*{selectedProdOrder}*.pdf", SearchOption.TopDirectoryOnly)
                                .FirstOrDefault();
                        }
                    }
                }
                if (!string.IsNullOrWhiteSpace(selectedPdfPath) && File.Exists(selectedPdfPath))
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "explorer.exe",
                        Arguments = $"/select,\"{Path.GetFullPath(selectedPdfPath)}\"",
                        UseShellExecute = true
                    });
                }
                else if (!string.IsNullOrWhiteSpace(targetDir) && Directory.Exists(targetDir))
                {
                    Process.Start(new ProcessStartInfo(targetDir) { UseShellExecute = true });
                }
            };

            btnOpenPdf = new Button
            {
                Text = "👁️ View Selected PDF",
                AutoSize = true,
                MinimumSize = new Size(0, 34),
                BackColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(6, 0, 6, 0),
                Enabled = false,
                Margin = new Padding(0, 0, 6, 0)
            };
            btnOpenPdf.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnOpenPdf.Click += (s, e) => OpenCurrentPdf();

            btnReportBug = new Button
            {
                Text = "⚠️ Report Parsing Bug",
                AutoSize = true,
                MinimumSize = new Size(0, 34),
                BackColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(6, 0, 6, 0),
                Enabled = false,
                Margin = new Padding(0, 0, 6, 0)
            };
            btnReportBug.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnReportBug.Click += (s, e) => ReportParsingBug();

            _btnScannerHealth = new Button
            {
                Text = "🩺 Scanner",
                AutoSize = true,
                MinimumSize = new Size(0, 34),
                BackColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(6, 0, 6, 0),
                Margin = new Padding(0)
            };
            _btnScannerHealth.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            _btnScannerHealth.Click += (s, e) =>
            {
                using var popup = new ScannerHealthForm(_cfg);
                popup.ShowDialog(this);
                UpdatePrintTabScannerStatus();
            };

            leftBtnFlow.Controls.AddRange(new Control[] { btnAutoRefreshToggle, btnOpenPdfFolder, btnOpenPdf, btnReportBug, _btnScannerHealth });

            btnSettings = new Button
            {
                Text = "⚙️ Settings",
                AutoSize = true,
                MinimumSize = new Size(0, 34),
                BackColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(8, 0, 8, 0),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                Margin = new Padding(8, 2, 0, 0)
            };
            btnSettings.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnSettings.Click += (s, e) =>
            {
                OpenSettingsWindow();
                RefreshSavedPdfTable();
            };

            topBar.Controls.Add(leftBtnFlow, 0, 0);
            topBar.Controls.Add(btnSettings, 1, 0);
            mainLayout.Controls.Add(topBar, 0, 0);

            // =================================================================
            // ROW 1: TEMPLATE STATUS (LEFT) & SCANNER + FOLDER STATUS + FD MONTH (RIGHT)
            // =================================================================
            var statusRow = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 2, 0, 4)
            };
            statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            lblPdfStatus = new Label
            {
                Text = "Template: None Selected",
                Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                ForeColor = Color.DimGray,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(4, 4, 8, 4)
            };

            var fdFlow = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0),
                Padding = new Padding(0, 1, 2, 0)
            };

            _lblPrintTabScannerStatus = new Label
            {
                AutoSize = true,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Padding = new Padding(8, 3, 8, 3),
                Margin = new Padding(0, 2, 8, 0),
                Text = "● Scanner: Checking...",
                ForeColor = Color.DimGray,
                BackColor = Color.FromArgb(241, 245, 249)
            };

            lblPrintFolderStatus = new Label
            {
                AutoSize = true,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Padding = new Padding(8, 3, 8, 3),
                Margin = new Padding(0, 2, 12, 0)
            };

            var lblFdTitle = new Label
            {
                Text = "Current FD Month:",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85),
                AutoSize = true,
                Margin = new Padding(0, 5, 4, 0)
            };

            lblFdMonth = new Label
            {
                Text = "679",
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(10, 88, 202),
                AutoSize = true,
                Margin = new Padding(0, 1, 0, 0)
            };

            fdFlow.Controls.AddRange(new Control[] { _lblPrintTabScannerStatus, lblPrintFolderStatus, lblFdTitle, lblFdMonth });
            statusRow.Controls.Add(lblPdfStatus, 0, 0);
            statusRow.Controls.Add(fdFlow, 1, 0);
            mainLayout.Controls.Add(statusRow, 0, 1);

            // =================================================================
            // ROW 2: MAIN SPLIT — LEFT PDF ORDERS (42%) | RIGHT FORM FIELDS (58%)
            // =================================================================
            var midSplit = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 2, 0, 8)
            };
            midSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42f));
            midSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58f));
            midSplit.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            var grpPdfList = new GroupBox
            {
                Text = " 📂 Saved Production Order PDFs ",
                Dock = DockStyle.Fill,
                Padding = new Padding(10, 8, 10, 10),
                Margin = new Padding(0, 0, 8, 0)
            };

            var pnlSearch = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 1,
                Margin = new Padding(0, 2, 0, 6)
            };
            pnlSearch.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            pnlSearch.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            pnlSearch.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            pnlSearch.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblSearchIcon = new Label
            {
                Text = "🔍 Search:",
                AutoSize = true,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 0, 6, 0)
            };

            txtSearchPdf = new TextBox
            {
                PlaceholderText = "Scan or type Order No...",
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Margin = new Padding(0, 2, 6, 2)
            };
            txtSearchPdf.KeyPress += (s, e) =>
            {
                if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
                    e.Handled = true;
            };
            txtSearchPdf.TextChanged += (s, e) =>
            {
                string digitsOnly = new string(txtSearchPdf.Text.Where(char.IsDigit).ToArray());
                if (txtSearchPdf.Text != digitsOnly)
                {
                    int pos = Math.Max(0, txtSearchPdf.SelectionStart - (txtSearchPdf.Text.Length - digitsOnly.Length));
                    txtSearchPdf.Text = digitsOnly;
                    txtSearchPdf.SelectionStart = Math.Min(pos, digitsOnly.Length);
                    return;
                }
                ApplyPdfSearchFilter();
            };

            txtSearchPdf.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    ApplyPdfSearchFilter();
                    txtSearchPdf.SelectAll();
                }
            };

            var btnClearSearch = new Button
            {
                Text = "✕",
                Size = new Size(30, txtSearchPdf.PreferredHeight),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 2, 0, 2)
            };
            btnClearSearch.FlatAppearance.BorderColor = Color.LightGray;
            btnClearSearch.Click += (s, e) =>
            {
                txtSearchPdf.Text = "";
                txtSearchPdf.Focus();
            };

            pnlSearch.Controls.Add(lblSearchIcon, 0, 0);
            pnlSearch.Controls.Add(txtSearchPdf, 1, 0);
            pnlSearch.Controls.Add(btnClearSearch, 2, 0);

            dgvSavedPdfs = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                MultiSelect = false,
                ReadOnly = true,
                RowHeadersVisible = false,
                EnableHeadersVisualStyles = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = 32,
                RowTemplate = { Height = 28 },
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                GridColor = Color.FromArgb(225, 228, 232)
            };
            dgvSavedPdfs.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            dgvSavedPdfs.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(30, 41, 59);
            dgvSavedPdfs.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            dgvSavedPdfs.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(241, 245, 249);
            dgvSavedPdfs.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(249, 250, 251);
            dgvSavedPdfs.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
            dgvSavedPdfs.Columns.Add(new DataGridViewCheckBoxColumn { Name = "SelectPrint", HeaderText = "Select", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 60 });
            dgvSavedPdfs.Columns.Add(new DataGridViewTextBoxColumn { Name = "OrderNo", HeaderText = "Prod Order", AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells, MinimumWidth = 95 });
            dgvSavedPdfs.Columns.Add(new DataGridViewTextBoxColumn { Name = "ReleaseDate", HeaderText = "Release Date", AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells, MinimumWidth = 115 });
            dgvSavedPdfs.Columns.Add(new DataGridViewTextBoxColumn { Name = "PrintState", HeaderText = "Status", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            dgvSavedPdfs.Columns.Add(new DataGridViewTextBoxColumn { Name = "FilePath", HeaderText = "Path", Visible = false });
            dgvSavedPdfs.SelectionChanged += (s, e) =>
            {
                if (dgvSavedPdfs.CurrentRow == null || dgvSavedPdfs.CurrentRow.Index < 0) return;
                int idx = dgvSavedPdfs.CurrentRow.Index;
                for (int i = 0; i < dgvSavedPdfs.Rows.Count; i++)
                    dgvSavedPdfs.Rows[i].Cells["SelectPrint"].Value = (i == idx);
                string? pdfPath = dgvSavedPdfs.Rows[idx].Cells["FilePath"].Value?.ToString();
                if (!string.IsNullOrEmpty(pdfPath) &&
                    File.Exists(pdfPath) &&
                    !string.Equals(_currentPdfPath, pdfPath, StringComparison.OrdinalIgnoreCase))
                {
                    LoadPdfFile(pdfPath);
                }
            };

            var leftPdfLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Margin = new Padding(0)
            };
            leftPdfLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            leftPdfLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            leftPdfLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            leftPdfLayout.Controls.Add(pnlSearch, 0, 0);
            leftPdfLayout.Controls.Add(dgvSavedPdfs, 0, 1);

            grpPdfList.Controls.Add(leftPdfLayout);
            midSplit.Controls.Add(grpPdfList, 0, 0);

            // Right GroupBox: Extracted Label Fields
            var grpForm = new GroupBox
            {
                Text = " 📝 Extracted Label Fields (Editable Preview) ",
                Dock = DockStyle.Fill,
                Padding = new Padding(14, 12, 14, 10),
                Margin = new Padding(0)
            };

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 4,
                RowCount = 9
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
            for (int r = 0; r < 9; r++)
                grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 36f));

            txtProdOrder = AddLabeledRow(grid, 0, 0, "Prod Order:");
            txtMatNo = AddLabeledRow(grid, 0, 2, "Material No:");
            txtSalesOrder = AddLabeledRow(grid, 1, 0, "Sales Order:");
            txtItemNo = AddLabeledRow(grid, 1, 2, "Item No:");
            txtCustomerShort = AddLabeledRow(grid, 2, 0, "Customer (Short):");

            // Full-width rows for long Customer PO, Customer Mat No & Customer Job No
            txtCustomerPo = AddLabeledRow(grid, 3, 0, "Customer PO:");
            grid.SetColumnSpan(txtCustomerPo, 3);
            txtCustMat = AddLabeledRow(grid, 4, 0, "Customer Mat No:");
            grid.SetColumnSpan(txtCustMat, 3);
            txtCustJob = AddLabeledRow(grid, 5, 0, "Customer Job No:");
            grid.SetColumnSpan(txtCustJob, 3);

            lblBsSize = new Label { Text = "BS Size / Header:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(2, 0, 6, 0), Visible = false };
            txtBsSize = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, 4, 8, 4), Visible = false };
            lblBsLength = new Label { Text = "BS Length (mm):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(12, 0, 6, 0), Visible = false };
            txtBsLength = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, 4, 8, 4), Visible = false };
            lblRunnerBlk = new Label { Text = "Runner BLK Qty:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(2, 0, 6, 0), Visible = false };
            txtRunnerBlk = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, 4, 8, 4), Visible = false };
            lblRailLength = new Label { Text = "Rail Length:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(12, 0, 6, 0), Visible = false };
            txtRailLength = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, 4, 8, 4), Visible = false };
            lblT1Length = new Label { Text = "T1 Length:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(2, 0, 6, 0), Visible = false };
            txtT1Length = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, 4, 8, 4), Visible = false };

            var clnPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(0, 4, 0, 0)
            };
            chkUseCln = new CheckBox { Text = "Include Runner Blk Qty 1:", AutoSize = true, Margin = new Padding(2, 5, 8, 0) };
            txtClnText = new TextBox { Text = "CLN", Width = 90, Margin = new Padding(0, 3, 0, 0) };
            clnPanel.Controls.AddRange(new Control[] { chkUseCln, txtClnText });
            grid.Controls.Add(clnPanel, 0, 8);
            grid.SetColumnSpan(clnPanel, 4);

            grpForm.Controls.Add(grid);
            midSplit.Controls.Add(grpForm, 1, 0);
            mainLayout.Controls.Add(midSplit, 0, 2);

            // =================================================================
            // ROW 3: SIDE-BY-SIDE PRINTING CARDS (ZEBRA LEFT 64% | PDF RIGHT 36%)
            // =================================================================
            var bottomSplit = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 4)
            };
            bottomSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 64f));
            bottomSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 36f));
            bottomSplit.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var printers = PrinterService.GetPrinters();

            // Left Bottom Card: Zebra Label Printing (ZPL + Open ZebraDesigner)
            var grpZpl = new GroupBox
            {
                Text = " 🏷️ Zebra Label Printing (ZPL) ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 8, 12, 10),
                Margin = new Padding(0, 0, 8, 0)
            };
            var zplLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 3,
                Margin = new Padding(0)
            };

            var qtyFlow = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = true, Margin = new Padding(0, 0, 0, 6) };
            qtyFlow.Controls.Add(new Label { Text = "Physical Copies:", Font = new Font("Segoe UI", 9f, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 6, 6, 0) });
            txtPrintCopies = new TextBox { Text = "1", Width = 55, TextAlign = HorizontalAlignment.Center, Margin = new Padding(0, 3, 10, 0) };
            var btnSwap = new Button { Text = "🔄 Swap Mode", AutoSize = true, MinimumSize = new Size(115, 29), BackColor = Color.White, FlatStyle = FlatStyle.Flat, Margin = new Padding(0, 1, 14, 0) };
            btnSwap.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnSwap.Click += (s, e) => SwapQtyMode();
            qtyFlow.Controls.AddRange(new Control[] { txtPrintCopies, btnSwap });
            qtyFlow.Controls.Add(new Label { Text = "Label Qty Text:", Font = new Font("Segoe UI", 9f, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 6, 6, 0) });
            txtOrderQty = new TextBox { Text = "0001", Width = 70, TextAlign = HorizontalAlignment.Center, Margin = new Padding(0, 3, 0, 0) };
            qtyFlow.Controls.Add(txtOrderQty);

            var ptrFlow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, RowCount = 1, Margin = new Padding(0, 0, 0, 8) };
            ptrFlow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            ptrFlow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            ptrFlow.Controls.Add(new Label { Text = "Zebra Printer:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 8, 0) }, 0, 0);
            cmbZebraPrinter = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 2, 0, 2) };
            cmbZebraPrinter.Items.AddRange(printers.ToArray());
            if (printers.Contains(_cfg.GetSelectedPrinter())) cmbZebraPrinter.SelectedItem = _cfg.GetSelectedPrinter();
            else if (printers.Any()) cmbZebraPrinter.SelectedIndex = 0;
            cmbZebraPrinter.SelectedIndexChanged += (s, e) => _cfg.SetSelectedPrinter(cmbZebraPrinter.Text);
            ptrFlow.Controls.Add(cmbZebraPrinter, 1, 0);

            var btnFlow = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = true, Margin = new Padding(0) };
            var btnPreview = new Button
            {
                Text = "🔍 Preview",
                AutoSize = true,
                MinimumSize = new Size(105, 34),
                BackColor = Color.FromArgb(232, 244, 253),
                ForeColor = Color.FromArgb(10, 88, 202),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 8, 2)
            };
            btnPreview.FlatAppearance.BorderColor = Color.FromArgb(158, 197, 254);
            btnPreview.Click += (s, e) => PreviewLabel();

            var btnPrintZpl = new Button
            {
                Text = "⚡ Print Label (ZPL)",
                AutoSize = true,
                MinimumSize = new Size(165, 34),
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 8, 2)
            };
            btnPrintZpl.FlatAppearance.BorderSize = 0;
            btnPrintZpl.Click += (s, e) => PrintSelectedOrCurrentLabels();

            var btnStopPrint = new Button
            {
                Text = "🛑 Stop",
                AutoSize = true,
                MinimumSize = new Size(90, 34),
                BackColor = Color.FromArgb(248, 215, 218),
                ForeColor = Color.FromArgb(132, 32, 41),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 8, 2)
            };
            btnStopPrint.FlatAppearance.BorderColor = Color.FromArgb(241, 174, 181);
            btnStopPrint.Click += (s, e) => StopPrinting();

            var btnOpenNlbl = new Button
            {
                Text = "✏️ ZebraDesigner",
                AutoSize = true,
                MinimumSize = new Size(145, 34),
                BackColor = Color.FromArgb(255, 243, 205),
                ForeColor = Color.FromArgb(102, 77, 3),
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 0, 2)
            };
            btnOpenNlbl.FlatAppearance.BorderColor = Color.FromArgb(255, 218, 106);
            btnOpenNlbl.Click += (s, e) => OpenEmbeddedNlblInZebraDesigner();

            btnFlow.Controls.AddRange(new Control[] { btnPreview, btnPrintZpl, btnStopPrint, btnOpenNlbl });

            zplLayout.Controls.Add(qtyFlow, 0, 0);
            zplLayout.Controls.Add(ptrFlow, 0, 1);
            zplLayout.Controls.Add(btnFlow, 0, 2);
            grpZpl.Controls.Add(zplLayout);
            bottomSplit.Controls.Add(grpZpl, 0, 0);

            // Right Bottom Card: Production Order Document Printing (PDF)
            var grpDoc = new GroupBox
            {
                Text = " 📄 A4 Production Order PDF Printing ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 8, 12, 10),
                Margin = new Padding(0)
            };
            var docLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 3,
                Margin = new Padding(0)
            };
            docLayout.Controls.Add(new Label
            {
                Text = "Select Document / Office Printer:",
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                AutoSize = true,
                Margin = new Padding(0, 4, 0, 6)
            }, 0, 0);

            cmbDocPrinter = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 0, 0, 10)
            };
            cmbDocPrinter.Items.AddRange(printers.ToArray());
            if (printers.Contains(_cfg.GetSelectedDocPrinter())) cmbDocPrinter.SelectedItem = _cfg.GetSelectedDocPrinter();
            else if (printers.Any()) cmbDocPrinter.SelectedIndex = 0;
            cmbDocPrinter.SelectedIndexChanged += (s, e) => _cfg.SetSelectedDocPrinter(cmbDocPrinter.Text);
            docLayout.Controls.Add(cmbDocPrinter, 0, 1);

            var btnPrintDoc = new Button
            {
                Text = "🖨️ Print Selected PDF Document",
                Dock = DockStyle.Fill,
                Height = 34,
                BackColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0)
            };
            btnPrintDoc.FlatAppearance.BorderColor = Color.FromArgb(148, 163, 184);
            btnPrintDoc.Click += (s, e) => PrintSelectedOrCurrentPdfDocs();
            docLayout.Controls.Add(btnPrintDoc, 0, 2);

            grpDoc.Controls.Add(docLayout);
            bottomSplit.Controls.Add(grpDoc, 1, 0);
            mainLayout.Controls.Add(bottomSplit, 0, 3);

            // =================================================================
            // ROW 4: BOTTOM STATUS BANNER
            // =================================================================
            lblPrintStatus = new Label { Text = "", Font = new Font("Segoe UI", 10f, FontStyle.Bold), Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter };
            mainLayout.Controls.Add(lblPrintStatus, 0, 4);

            // Wire persistent network memory auto-save on all editable preview fields
            WirePersistentFieldEvents();

            RefreshSavedPdfTable();

            _scannerTimer = new System.Windows.Forms.Timer { Interval = 2500 };
            _scannerTimer.Tick += (s, e) => UpdatePrintTabScannerStatus();
            _scannerTimer.Start();
            UpdatePrintTabScannerStatus();
        }
        private TextBox AddLabeledRow(TableLayoutPanel grid, int row, int colOffset, string labelText)
        {
            int leftMargin = colOffset > 0 ? 12 : 2;
            grid.Controls.Add(new Label
            {
                Text = labelText,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(leftMargin, 0, 6, 0)
            }, colOffset, row);

            var tb = new TextBox
            {
                Dock = DockStyle.Fill,
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Margin = new Padding(0, 4, 8, 4)
            };
            grid.Controls.Add(tb, colOffset + 1, row);
            return tb;
        }

        // =====================================================================
        // SHARED NETWORK PERSISTENT FIELD MEMORY AUTO-SAVE
        // =====================================================================
        private void WirePersistentFieldEvents()
        {
            _fieldSaveDebounceTimer = new System.Windows.Forms.Timer { Interval = 250 };
            _fieldSaveDebounceTimer.Tick += (s, e) =>
            {
                _fieldSaveDebounceTimer.Stop();
                SaveCurrentFieldsToNetwork();
            };

            TextBox[] previewBoxes =
            {
                txtProdOrder, txtMatNo, txtSalesOrder, txtItemNo,
                txtCustomerShort, txtCustomerPo, txtCustMat, txtCustJob,
                txtBsSize, txtBsLength, txtRunnerBlk, txtRailLength,
                txtT1Length, txtClnText, txtPrintCopies, txtOrderQty
            };

            foreach (var tb in previewBoxes)
            {
                if (tb != null)
                    tb.TextChanged += (s, e) => QueueSaveFieldsToNetwork();
            }

            if (chkUseCln != null)
                chkUseCln.CheckedChanged += (s, e) => QueueSaveFieldsToNetwork();
        }

        private void QueueSaveFieldsToNetwork()
        {
            if (_isLoadingPdfFields) return;
            _fieldSaveDebounceTimer?.Stop();
            _fieldSaveDebounceTimer?.Start();
        }

        private void SaveCurrentFieldsToNetwork()
        {
            if (_isLoadingPdfFields) return;

            string prodOrder = txtProdOrder.Text.Trim();
            if (string.IsNullOrWhiteSpace(prodOrder) && !string.IsNullOrWhiteSpace(_currentPdfPath))
            {
                prodOrder = Path.GetFileNameWithoutExtension(_currentPdfPath)
                    .Replace("Production_Order_", "", StringComparison.OrdinalIgnoreCase)
                    .Trim();
            }
            if (string.IsNullOrWhiteSpace(prodOrder)) return;

            var fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["template_type"] = _templateType,
                ["prod_order"] = txtProdOrder.Text.Trim(),
                ["mat_no"] = txtMatNo.Text.Trim(),
                ["sales_order"] = txtSalesOrder.Text.Trim(),
                ["item_no"] = txtItemNo.Text.Trim(),
                ["customer_short"] = txtCustomerShort.Text.Trim(),
                ["customer_po"] = txtCustomerPo.Text.Trim(),
                ["cust_mat_no"] = txtCustMat.Text.Trim(),
                ["cust_job_no"] = txtCustJob.Text.Trim(),
                ["bs_size"] = txtBsSize.Text.Trim(),
                ["bs_length"] = txtBsLength.Text.Trim(),
                ["runner_blk_qty"] = txtRunnerBlk.Text.Trim(),
                ["rail_length"] = txtRailLength.Text.Trim(),
                ["t1_length"] = txtT1Length.Text.Trim(),
                ["order_qty"] = txtOrderQty.Text.Trim(),
                ["print_copies"] = txtPrintCopies.Text.Trim(),
                ["use_cln"] = chkUseCln.Checked.ToString(),
                ["cln_text"] = txtClnText.Text.Trim()
            };

            string targetPath = !string.IsNullOrWhiteSpace(_currentPdfPath) ? _currentPdfPath : GetCleanTargetDir();
            SharedFieldMemoryService.SaveOrderFields(prodOrder, fields, targetPath);
        }


        // =====================================================================
        // TAB 2: EXCEL -> SAP CO03 -> OMS EMAIL PDF BATCH AUTOMATION
        // =====================================================================
        private void BuildBatchOmsTab(Control parent)
        {
            _sapBatch = new SAPBatchProcessor(
                GetCleanTargetDir,
                AppendBatchLog,
                UpdateBatchRowStatus,
                UpdateBatchBanner);

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                Padding = new Padding(2)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 0: Top Toolbar
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 1: Checklist + Start/Stop Card
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 2: Live Status Banner
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));  // Row 3: Orders DataGridView
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 145f)); // Row 4: Automation Log
            parent.Controls.Add(layout);

            // Row 0: Top Excel Toolbar
            var pnlExcel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, 8)
            };

            btnLoadExcelBatch = new Button
            {
                Text = "📂 Load Excel Sheet",
                AutoSize = true,
                MinimumSize = new Size(165, 34),
                Padding = new Padding(10, 0, 10, 0),
                BackColor = Color.FromArgb(232, 244, 253),
                ForeColor = Color.FromArgb(10, 88, 202),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 10, 0)
            };
            btnLoadExcelBatch.FlatAppearance.BorderColor = Color.FromArgb(158, 197, 254);
            btnLoadExcelBatch.Click += (s, e) => LoadBatchExcelFromDialog();

            var btnSelectAll = new Button
            {
                Text = "☑️ Select All",
                AutoSize = true,
                MinimumSize = new Size(110, 34),
                Margin = new Padding(0, 0, 8, 0)
            };
            btnSelectAll.Click += (s, e) =>
            {
                if (_sapBatch.IsRunning) return;
                foreach (DataGridViewRow r in dgvBatchOrders.Rows)
                    if (r.Visible) r.Cells["Process"].Value = true;
                SaveBatchState();
            };

            var btnDeselectAll = new Button
            {
                Text = "☐ Deselect All",
                AutoSize = true,
                MinimumSize = new Size(120, 34),
                Margin = new Padding(0, 0, 8, 0)
            };
            btnDeselectAll.Click += (s, e) =>
            {
                if (_sapBatch.IsRunning) return;
                foreach (DataGridViewRow r in dgvBatchOrders.Rows)
                    r.Cells["Process"].Value = false;
                SaveBatchState();
            };

            var btnClearList = new Button
            {
                Text = "🗑️ Clear List",
                AutoSize = true,
                MinimumSize = new Size(110, 34),
                Margin = new Padding(0, 0, 14, 0)
            };
            btnClearList.Click += (s, e) =>
            {
                if (_sapBatch.IsRunning) return;
                dgvBatchOrders.Rows.Clear();
                lblBatchFile.Text = "No Excel file loaded.";
                lblBatchFile.ForeColor = Color.DimGray;
                UpdateBatchBanner("Ready. Load an Excel sheet to read Production Orders.", false, "gray");
                SaveBatchState();
            };

            lblBatchFile = new Label
            {
                Text = "No Excel file loaded.",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Italic),
                ForeColor = Color.DimGray,
                Margin = new Padding(2, 8, 0, 0)
            };

            pnlExcel.Controls.AddRange(new Control[] { btnLoadExcelBatch, btnSelectAll, btnDeselectAll, btnClearList, lblBatchFile });
            layout.Controls.Add(pnlExcel, 0, 0);

            // Row 1: Checklist + Start/Stop Card
            var grpActionCard = new GroupBox
            {
                Text = " SAP CO03 -> OMS Batch Control && Pre-Start Checklist ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 8, 12, 10),
                Margin = new Padding(0, 0, 0, 6)
            };

            var cardGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 2,
                Margin = new Padding(0)
            };
            cardGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            cardGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            cardGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            cardGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var pnlChecklist = new Panel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.FromArgb(255, 249, 230),
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(10, 6, 10, 6),
                Margin = new Padding(0, 0, 0, 8)
            };
            var lblInstructions = new Label
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ForeColor = Color.FromArgb(102, 60, 0),
                Font = new Font("Segoe UI", 9f),
                Text = "📋 Before Clicking Start:   " +
                       "① Log in to SAP GUI and keep the SAP window open (not minimized).   " +
                       "② Verify SAP Print defaults to OMS Email.\r\n" +
                       "③ Hands off mouse/keyboard once started — press 'Q' anytime for instant Emergency Stop."
            };
            pnlChecklist.Controls.Add(lblInstructions);
            cardGrid.Controls.Add(pnlChecklist, 0, 0);
            cardGrid.SetColumnSpan(pnlChecklist, 2);

            var leftSettingsFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(0, 2, 0, 0)
            };

            leftSettingsFlow.Controls.Add(new Label
            {
                Text = "Start Countdown (sec):",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular),
                Margin = new Padding(0, 7, 6, 0)
            });

            numCountdown = new NumericUpDown
            {
                Minimum = 1,
                Maximum = 15,
                Value = Math.Clamp(_cfg.GetSapCountdown(), 1, 15),
                Width = 58,
                Margin = new Padding(0, 4, 18, 0)
            };
            numCountdown.ValueChanged += (s, e) => _cfg.SetSapCountdown((int)numCountdown.Value);
            leftSettingsFlow.Controls.Add(numCountdown);

            chkSkipCrtd = new CheckBox
            {
                Text = "Skip Unreleased (CRTD) Orders",
                Checked = false,
                AutoSize = true,
                Margin = new Padding(0, 6, 8, 0)
            };
            chkSkipCrtd.CheckedChanged += (s, e) =>
            {
                if (!_isRestoringBatchState)
                    SaveBatchState();
            };
            leftSettingsFlow.Controls.Add(chkSkipCrtd);

            var rightActionFlow = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };

            btnStartBatchOms = new Button
            {
                Text = "▶️ Start Batch Printing",
                AutoSize = true,
                MinimumSize = new Size(195, 36),
                Padding = new Padding(12, 0, 12, 0),
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 10, 0)
            };
            btnStartBatchOms.FlatAppearance.BorderSize = 0;
            btnStartBatchOms.Click += (s, e) => StartBatchOmsRun();

            btnStopBatchOms = new Button
            {
                Text = "🛑 Emergency Stop (Q)",
                AutoSize = true,
                MinimumSize = new Size(175, 36),
                Padding = new Padding(12, 0, 12, 0),
                BackColor = Color.FromArgb(248, 215, 218),
                ForeColor = Color.FromArgb(132, 32, 41),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Enabled = false,
                Margin = new Padding(0)
            };
            btnStopBatchOms.FlatAppearance.BorderColor = Color.FromArgb(241, 174, 181);
            btnStopBatchOms.Click += (s, e) =>
            {
                Win32Helper.GlobalQTriggered = true;
                _sapBatch.RequestStop();
            };

            rightActionFlow.Controls.AddRange(new Control[] { btnStartBatchOms, btnStopBatchOms });
            cardGrid.Controls.Add(leftSettingsFlow, 0, 1);
            cardGrid.Controls.Add(rightActionFlow, 1, 1);
            grpActionCard.Controls.Add(cardGrid);
            layout.Controls.Add(grpActionCard, 0, 1);

            // Row 2: Status Banner (Left) + Live Production Order Search Box (Right)
            var bannerSearchBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 4,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 4)
            };
            bannerSearchBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f)); // Left: Status Banner
            bannerSearchBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // "🔍 Search Order:"
            bannerSearchBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // Search TextBox
            bannerSearchBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // Clear '✕' Button
            bannerSearchBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            lblBatchBanner = new Label
            {
                Text = "Ready. Load an Excel sheet to read Production Orders.",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.DimGray,
                Margin = new Padding(4, 0, 8, 0)
            };

            var lblBatchSearch = new Label
            {
                Text = "🔍 Search Order:",
                AutoSize = true,
                Anchor = AnchorStyles.Right,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Margin = new Padding(8, 0, 6, 0)
            };

            txtSearchBatchOrder = new TextBox
            {
                Width = 185,
                PlaceholderText = "Type Production Order...",
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 2, 4, 2)
            };
            txtSearchBatchOrder.TextChanged += (s, e) => ApplyBatchOrderSearchFilter();

            var btnClearBatchSearch = new Button
            {
                Text = "✕",
                Size = new Size(30, txtSearchBatchOrder.PreferredHeight),
                FlatStyle = FlatStyle.Flat,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 2, 0, 2)
            };
            btnClearBatchSearch.FlatAppearance.BorderColor = Color.LightGray;
            btnClearBatchSearch.Click += (s, e) => txtSearchBatchOrder.Text = "";

            bannerSearchBar.Controls.Add(lblBatchBanner, 0, 0);
            bannerSearchBar.Controls.Add(lblBatchSearch, 1, 0);
            bannerSearchBar.Controls.Add(txtSearchBatchOrder, 2, 0);
            bannerSearchBar.Controls.Add(btnClearBatchSearch, 3, 0);
            layout.Controls.Add(bannerSearchBar, 0, 2);


            // Row 3: Orders DataGridView
            dgvBatchOrders = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = true,
                AllowUserToResizeRows = false,
                ReadOnly = true,
                RowHeadersVisible = false,
                EnableHeadersVisualStyles = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = 32,
                RowTemplate = { Height = 28 },
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                GridColor = Color.FromArgb(225, 228, 232),
                Margin = new Padding(0, 0, 0, 8)
            };

            dgvBatchOrders.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            dgvBatchOrders.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(30, 41, 59);
            dgvBatchOrders.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            dgvBatchOrders.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(241, 245, 249);
            dgvBatchOrders.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(249, 250, 251);

            dgvBatchOrders.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Process", HeaderText = "Run", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 50 });
            dgvBatchOrders.Columns.Add(new DataGridViewTextBoxColumn { Name = "ExcelRow", HeaderText = "No.", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 55 });
            dgvBatchOrders.Columns.Add(new DataGridViewTextBoxColumn { Name = "OrderNo", HeaderText = "Production Order", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 145 });
            dgvBatchOrders.Columns.Add(new DataGridViewTextBoxColumn { Name = "Release", HeaderText = "Release", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 120 });
            dgvBatchOrders.Columns.Add(new DataGridViewTextBoxColumn { Name = "Material", HeaderText = "Material / Customer", FillWeight = 40 });
            dgvBatchOrders.Columns.Add(new DataGridViewTextBoxColumn { Name = "SysStatus", HeaderText = "Sys.Status", FillWeight = 28 });
            dgvBatchOrders.Columns.Add(new DataGridViewTextBoxColumn { Name = "Status", HeaderText = "OMS Batch Status", FillWeight = 24 });

            dgvBatchOrders.CellClick += (s, e) =>
            {
                if (_sapBatch.IsRunning || e.RowIndex < 0) return;
                var cell = dgvBatchOrders.Rows[e.RowIndex].Cells["Process"];
                bool current = Convert.ToBoolean(cell.Value ?? false);
                cell.Value = !current;
                SaveBatchState();
            };

            layout.Controls.Add(dgvBatchOrders, 0, 3);

            // Row 4: Automation Log
            var grpLog = new GroupBox
            {
                Text = " SAP CO03 OMS Automation Log ",
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 4, 8, 6),
                Margin = new Padding(0)
            };
            txtBatchLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(248, 249, 250),
                BorderStyle = BorderStyle.None,
                Font = new Font("Consolas", 9f)
            };
            grpLog.Controls.Add(txtBatchLog);
            layout.Controls.Add(grpLog, 0, 4);

            LoadSavedBatchState();
        }

        // =====================================================================
        // PERSISTENT STORAGE FOR LOADED EXCEL ORDERS & STATUS
        // =====================================================================
        public sealed class SavedBatchRow
        {
            public bool Process { get; set; }
            public int RowNo { get; set; }
            public string OrderNo { get; set; } = "";
            public string Material { get; set; } = "";
            public string SysStatus { get; set; } = "";
            public string Release { get; set; } = ""; // <-- ADD THIS LINE
            public string Status { get; set; } = "Pending";
        }

        public sealed class SavedBatchState
        {
            public string FileLabel { get; set; } = "No Excel file loaded.";
            public bool SkipCrtd { get; set; }
            public List<SavedBatchRow> Rows { get; set; } = new();
        }

        private static readonly string BATCH_STATE_FILE = Path.Combine(AppContext.BaseDirectory, "oms_batch_state.json");

        private void SaveBatchState()
        {
            try
            {
                if (dgvBatchOrders == null || dgvBatchOrders.IsDisposed) return;

                var state = new SavedBatchState
                {
                    FileLabel = lblBatchFile?.Text ?? "No Excel file loaded.",
                    SkipCrtd = chkSkipCrtd?.Checked ?? false
                };

                foreach (DataGridViewRow r in dgvBatchOrders.Rows)
                {
                    if (r.IsNewRow) continue;
                    int.TryParse(r.Cells["ExcelRow"].Value?.ToString(), out int no);
                    state.Rows.Add(new SavedBatchRow
                    {
                        Process = Convert.ToBoolean(r.Cells["Process"].Value ?? false),
                        RowNo = no,
                        OrderNo = r.Cells["OrderNo"].Value?.ToString() ?? "",
                        Material = r.Cells["Material"].Value?.ToString() ?? "",
                        SysStatus = r.Cells["SysStatus"].Value?.ToString() ?? "",
                        Release = r.Cells["Release"].Value?.ToString() ?? "",
                        Status = r.Cells["Status"].Value?.ToString() ?? "Pending"
                    });
                }

                string json = JsonSerializer.Serialize(state, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(BATCH_STATE_FILE, json);
            }
            catch { }
        }

        private void LoadSavedBatchState()
        {
            try
            {
                if (!File.Exists(BATCH_STATE_FILE)) return;
                string json = File.ReadAllText(BATCH_STATE_FILE);
                var state = JsonSerializer.Deserialize<SavedBatchState>(json);
                if (state == null) return;

                _isRestoringBatchState = true;
                chkSkipCrtd.Checked = state.SkipCrtd;
                dgvBatchOrders.Rows.Clear();

                foreach (var r in state.Rows)
                {
                    string rel = DateTime.TryParse(r.Release, out DateTime dt)
                        ? dt.ToString("dd-MMM-yyyy", System.Globalization.CultureInfo.InvariantCulture)
                        : r.Release;

                    dgvBatchOrders.Rows.Add(r.Process, r.RowNo, r.OrderNo, rel, r.Material, r.SysStatus, r.Status);
                }

                if (state.Rows.Count > 0)
                {
                    lblBatchFile.Text = state.FileLabel;
                    lblBatchFile.ForeColor = Color.DarkGreen;
                    int sent = state.Rows.Count(x => x.Status.Contains("✅"));
                    int failed = state.Rows.Count(x => x.Status.Contains("❌"));
                    UpdateBatchBanner($"📂 Restored {state.Rows.Count} orders ({sent} Sent, {failed} Failed) from previous session.", false, "green");
                    RefreshSavedPdfTable();
                }
            }
            catch { }
            finally
            {
                _isRestoringBatchState = false;
            }
        }

        // =====================================================================
        // FLOATING STATUS HUD OVERLAY
        // =====================================================================
        private sealed class FloatingOverlayForm : Form
        {
            protected override bool ShowWithoutActivation => true;
            protected override CreateParams CreateParams
            {
                get
                {
                    var cp = base.CreateParams;
                    cp.ExStyle |= 0x00000008; // WS_EX_TOPMOST
                    return cp;
                }
            }
        }

        private void ShowBatchOverlay()
        {
            if (InvokeRequired)
            {
                BeginInvoke(new Action(ShowBatchOverlay));
                return;
            }

            CloseBatchOverlay();
            var screen = Screen.PrimaryScreen!.WorkingArea;

            _batchOverlay = new FloatingOverlayForm
            {
                FormBorderStyle = FormBorderStyle.None,
                StartPosition = FormStartPosition.Manual,
                Size = new Size(400, 118),
                Location = new Point(screen.Right - 416, screen.Bottom - 134),
                BackColor = Color.FromArgb(30, 41, 59),
                ShowInTaskbar = false,
                TopMost = true,
                Padding = new Padding(12, 10, 12, 10)
            };

            var topRow = new Panel { Dock = DockStyle.Top, Height = 28 };
            var lblTitle = new Label
            {
                Text = "⚡ SAP CO03 Batch Running",
                ForeColor = Color.FromArgb(56, 189, 248),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(0, 3)
            };

            var btnMiniStop = new Button
            {
                Text = "🛑 Stop (Q)",
                Size = new Size(96, 26),
                Dock = DockStyle.Right,
                BackColor = Color.FromArgb(220, 53, 69),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat
            };
            btnMiniStop.FlatAppearance.BorderSize = 0;
            btnMiniStop.Click += (s, e) =>
            {
                Win32Helper.GlobalQTriggered = true;
                _sapBatch.RequestStop();
            };

            topRow.Controls.Add(lblTitle);
            topRow.Controls.Add(btnMiniStop);

            _lblOverlayProgress = new Label
            {
                Text = "Preparing SAP window...",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Dock = DockStyle.Top,
                Height = 34,
                TextAlign = ContentAlignment.MiddleLeft
            };

            _lblOverlayAction = new Label
            {
                Text = "Action: Please OPEN your SAP GUI window now!",
                ForeColor = Color.FromArgb(203, 213, 225),
                Font = new Font("Segoe UI", 9f),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };

            _batchOverlay.Controls.Add(_lblOverlayAction);
            _batchOverlay.Controls.Add(_lblOverlayProgress);
            _batchOverlay.Controls.Add(topRow);
            _batchOverlay.Show();
        }

        private void CloseBatchOverlay()
        {
            if (IsDisposed) return;
            if (InvokeRequired)
            {
                BeginInvoke(new Action(CloseBatchOverlay));
                return;
            }

            if (_batchOverlay != null && !_batchOverlay.IsDisposed)
            {
                _batchOverlay.Close();
                _batchOverlay.Dispose();
            }
            _batchOverlay = null;
            _lblOverlayProgress = null;
            _lblOverlayAction = null;
        }

        // =====================================================================
        // EXECUTE BATCH RUN
        // =====================================================================
        private void StartBatchOmsRun()
        {
            if (_sapBatch.IsRunning) return;

            if (_sapBatch.GetSapHwnd() == IntPtr.Zero)
            {
                MessageBox.Show(
                    "SAP GUI window was not found.\n\nPlease open and log in to SAP GUI first before starting batch printing.",
                    "SAP Window Not Open",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            var ordersToRun = new List<(int GridRowIndex, string OrderNo)>();
            bool skipCrtd = chkSkipCrtd.Checked;

            for (int i = 0; i < dgvBatchOrders.Rows.Count; i++)
            {
                var row = dgvBatchOrders.Rows[i];
                bool isChecked = Convert.ToBoolean(row.Cells["Process"].Value ?? false);
                if (!isChecked) continue;

                string orderNo = (row.Cells["OrderNo"].Value?.ToString() ?? "").Trim();
                string sysStat = (row.Cells["SysStatus"].Value?.ToString() ?? "").ToUpperInvariant();

                if (skipCrtd && sysStat.Contains("CRTD"))
                {
                    row.Cells["Status"].Value = "Skipped (CRTD) ⏭️";
                    continue;
                }

                if (!string.IsNullOrEmpty(orderNo))
                {
                    row.Cells["Status"].Value = "Queued ⏳";
                    ordersToRun.Add((i, orderNo));
                }
            }

            SaveBatchState();

            if (!ordersToRun.Any())
            {
                MessageBox.Show("No checked orders to process. Please load an Excel file first.", "No Orders Queued", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string omsDevice = "";
            _sapBatch.CountdownSeconds = (int)numCountdown.Value;

            btnLoadExcelBatch.Enabled = false;
            btnStartBatchOms.Enabled = false;
            btnStopBatchOms.Enabled = true;

            IntPtr formHandle = Handle;
            Win32Helper.RegisterHotKey(formHandle, Win32Helper.HOTKEY_ID_STOP_Q, 0, Win32Helper.VK_Q);
            ShowBatchOverlay();

            var workerThread = new System.Threading.Thread(() =>
            {
                _sapBatch.ProcessOrdersOms(ordersToRun, omsDevice, () =>
                {
                    if (!IsDisposed)
                    {
                        BeginInvoke(new Action(() =>
                        {
                            CloseBatchOverlay();
                            SaveBatchState();
                            Win32Helper.UnregisterHotKey(formHandle, Win32Helper.HOTKEY_ID_STOP_Q);
                            btnLoadExcelBatch.Enabled = true;
                            btnStartBatchOms.Enabled = true;
                            btnStopBatchOms.Enabled = false;

                            int sent = 0, stopped = 0;
                            var failedOrders = new List<string>();

                            foreach (var (rowIdx, ordNo) in ordersToRun)
                            {
                                string st = dgvBatchOrders.Rows[rowIdx].Cells["Status"].Value?.ToString() ?? "";
                                if (st.Contains("✅")) sent++;
                                else if (st.Contains("❌")) failedOrders.Add(ordNo);
                                else if (st.Contains("⏹")) stopped++;
                            }

                            string summaryMsg =
                                $"Batch Printing Complete\n\n" +
                                $"• Total Queued: {ordersToRun.Count}\n" +
                                $"• Sent to OMS: {sent}\n" +
                                $"• Failed: {failedOrders.Count}" +
                                (stopped > 0 ? $"\n• Stopped: {stopped}" : "") +
                                (failedOrders.Any() ? $"\n\nFailed Orders:\n• {string.Join("\n• ", failedOrders)}" : "");

                            MessageBox.Show(
                                this,
                                summaryMsg,
                                "Batch Printing Summary",
                                MessageBoxButtons.OK,
                                failedOrders.Any() || stopped > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
                        }));
                    }
                });
            })
            {
                IsBackground = true
            };
            workerThread.SetApartmentState(System.Threading.ApartmentState.STA);
            workerThread.Start();
        }

        private void AppendBatchLog(string message)
        {
            if (IsDisposed) return;
            if (InvokeRequired)
            {
                BeginInvoke(new Action<string>(AppendBatchLog), message);
                return;
            }
            txtBatchLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{Environment.NewLine}");
        }

        private void UpdateBatchRowStatus(int gridRowIndex, string statusText)
        {
            if (IsDisposed) return;
            if (InvokeRequired)
            {
                BeginInvoke(new Action<int, string>(UpdateBatchRowStatus), gridRowIndex, statusText);
                return;
            }

            if (gridRowIndex >= 0 && gridRowIndex < dgvBatchOrders.Rows.Count)
            {
                string ord = dgvBatchOrders.Rows[gridRowIndex].Cells["OrderNo"].Value?.ToString() ?? "";
                if (_lblOverlayAction != null && !_lblOverlayAction.IsDisposed)
                    _lblOverlayAction.Text = $"Action: {statusText}  (Order {ord})";

                dgvBatchOrders.Rows[gridRowIndex].Cells["Status"].Value = statusText;
                dgvBatchOrders.InvalidateRow(gridRowIndex);
                try
                {
                    dgvBatchOrders.FirstDisplayedScrollingRowIndex = Math.Max(0, gridRowIndex - 3);
                }
                catch { }
            }
        }

        private void UpdateBatchBanner(string text, bool isError, string? colorHint)
        {
            if (IsDisposed) return;
            if (InvokeRequired)
            {
                BeginInvoke(new Action<string, bool, string?>(UpdateBatchBanner), text, isError, colorHint);
                return;
            }

            lblBatchBanner.Text = text;
            lblBatchBanner.ForeColor = colorHint switch
            {
                "green" => Color.FromArgb(15, 81, 50),
                "orange" => Color.FromArgb(180, 100, 0),
                "blue" => Color.FromArgb(10, 88, 202),
                "red" => Color.FromArgb(180, 30, 40),
                _ => isError ? Color.Red : Color.DimGray
            };

            if (_lblOverlayProgress != null && !_lblOverlayProgress.IsDisposed)
                _lblOverlayProgress.Text = text;
        }
        private void ApplyBatchOrderSearchFilter()
        {
            if (dgvBatchOrders == null || dgvBatchOrders.IsDisposed) return;

            string query = (txtSearchBatchOrder?.Text ?? "").Trim();
            foreach (DataGridViewRow r in dgvBatchOrders.Rows)
            {
                string ord = r.Cells["OrderNo"].Value?.ToString() ?? "";
                r.Visible = string.IsNullOrEmpty(query) || ord.Contains(query, StringComparison.OrdinalIgnoreCase);
            }
        }

        private void LoadBatchExcelFromDialog()
        {
            if (_sapBatch.IsRunning) return;

            using var ofd = new OpenFileDialog
            {
                Title = "Select Production Order Excel File",
                Filter = "Excel Workbook (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|CSV Files (*.csv)|*.csv"
            };
            if (ofd.ShowDialog() != DialogResult.OK) return;

            RunWithLoading("Reading Production Orders...", () =>
            {
                try
                {
                    dgvBatchOrders.Rows.Clear();
                    int loadedCount = 0;
                    int skippedRows = 0;

                    if (ofd.FileName.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
                    {
                        var lines = File.ReadAllLines(ofd.FileName);
                        foreach (string line in lines)
                        {
                            var cols = line.Split(',');
                            if (cols.Length < 2) continue;

                            string colB = NormalizeOrderText(cols.ElementAt(1));
                            if (IsValidOrderNumber(colB))
                            {
                                string custOrMat = cols.Length > 5
                                    ? $"{cols.ElementAt(5).Trim('"')} | {cols.ElementAt(4).Trim('"')}"
                                    : "";
                                string sysStat = cols.Length > 8 ? cols.ElementAt(8).Trim('"') : "";
                                string rawColK = cols.Length > 10 ? cols.ElementAt(10).Trim('"').Trim() : "";
                                string colK = DateTime.TryParse(rawColK, out DateTime csvDt)
                                    ? csvDt.ToString("dd-MMM-yyyy", System.Globalization.CultureInfo.InvariantCulture)
                                    : rawColK;

                                dgvBatchOrders.Rows.Add(true, loadedCount + 1, colB, colK, custOrMat.Trim(' ', '|'), sysStat, "Pending");
                                loadedCount++;
                            }
                            else
                            {
                                skippedRows++;
                            }
                        }
                    }
                    else
                    {
                        _lookup.LoadSapExportReleaseDates(ofd.FileName);

                        using var fs = new FileStream(ofd.FileName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                        using var wb = new ClosedXML.Excel.XLWorkbook(fs);
                        var ws = wb.Worksheet(1);

                        foreach (var row in ws.RowsUsed())
                        {
                            string colB = NormalizeOrderText(row.Cell(2).GetValue<string>());
                            if (IsValidOrderNumber(colB))
                            {
                                string colE = row.Cell(5).GetValue<string>().Trim();
                                string colF = row.Cell(6).GetValue<string>().Trim();
                                string colI = row.Cell(9).GetValue<string>().Trim();
                                string colK = FormatExcelDateCell(row.Cell(11));

                                string info = string.IsNullOrEmpty(colF) && string.IsNullOrEmpty(colE)
                                    ? ""
                                    : $"{colF} {(string.IsNullOrEmpty(colE) ? "" : "- " + colE)}".Trim();

                                dgvBatchOrders.Rows.Add(true, loadedCount + 1, colB, colK, info, colI, "Pending");
                                loadedCount++;
                            }
                            else
                            {
                                skippedRows++;
                            }
                        }
                    }

                    string loadedDate = DateTime.Now.ToString("dd-MMM-yyyy, hh:mm tt", System.Globalization.CultureInfo.InvariantCulture);
                    lblBatchFile.Text = $"{Path.GetFileName(ofd.FileName)} ({loadedCount} orders | Loaded: {loadedDate})";
                    lblBatchFile.ForeColor = Color.DarkGreen;

                    AppendBatchLog($"📂 Loaded {loadedCount} production orders from '{Path.GetFileName(ofd.FileName)}' on {loadedDate} (skipped {skippedRows} header/empty rows).");
                    UpdateBatchBanner($"✅ Loaded {loadedCount} Production Orders. Ready to print via OMS.", false, "green");
                    SaveBatchState();
                    RefreshSavedPdfTable();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Failed to read Excel file:\n\n{ex.Message}", "Excel Read Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    UpdateBatchBanner($"❌ Error loading Excel: {ex.Message}", true, "red");
                }
            });
        }
        private static string FormatExcelDateCell(ClosedXML.Excel.IXLCell cell)
        {
            if (cell == null || cell.IsEmpty()) return "";

            if (cell.DataType == ClosedXML.Excel.XLDataType.DateTime)
                return cell.GetDateTime().ToString("dd-MMM-yyyy", System.Globalization.CultureInfo.InvariantCulture);

            string raw = cell.GetValue<string>().Trim();
            if (DateTime.TryParse(raw, out DateTime dt))
                return dt.ToString("dd-MMM-yyyy", System.Globalization.CultureInfo.InvariantCulture);

            return raw;
        }
        private static string NormalizeOrderText(string raw)
        {
            string val = (raw ?? "").Trim().Trim('"');
            if (val.EndsWith(".0"))
                val = val.Substring(0, val.Length - 2);
            return val;
        }

        private static bool IsValidOrderNumber(string val)
        {
            return !string.IsNullOrWhiteSpace(val) && val.Length >= 6 && val.All(char.IsDigit);
        }

        // =====================================================================
        // TAB 3: OUTLOOK "SAP OMS Prints" FOLDER -> SAVE & RENAME TO {OrderNo}.pdf
        // =====================================================================
        private static readonly string SAVED_OMS_MAILS_FILE =
            Path.Combine(AppContext.BaseDirectory, "oms_saved_emails.json");

        private void BuildOmsEmailSaverTab(Control parent)
        {
            LoadSavedOmsMailIds();

            _omsWatchTimer = new System.Windows.Forms.Timer { Interval = 1000 }; // Real-time (1 second)
            _omsWatchTimer.Tick += async (s, e) => await ScanSapOmsPrintsFolderAsync(isAutoPoll: true);

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                Padding = new Padding(2)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 0: Save Destination Folder Card
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 1: Simple Download Control Card
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // Row 2: Live Status Banner
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));  // Row 3: Downloaded PDFs Table
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 135f)); // Row 4: Activity Log
            parent.Controls.Add(layout);

            // =================================================================
            // ROW 0: WHERE TO SAVE THE PDFs
            // =================================================================
            var grpSaveDir = new GroupBox
            {
                Text = " 1. Save Location (PDFs are automatically named by Production Order, e.g. 22841596.pdf) ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 8, 12, 10),
                Margin = new Padding(0, 0, 0, 8)
            };

            var dirGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ColumnCount = 4,
                RowCount = 1,
                Margin = new Padding(0)
            };
            dirGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            dirGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            dirGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            dirGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var btnSelectSaveDir = new Button
            {
                Text = "📁 Change Save Folder",
                AutoSize = true,
                MinimumSize = new Size(165, 34),
                Padding = new Padding(10, 0, 10, 0),
                BackColor = Color.FromArgb(232, 244, 253),
                ForeColor = Color.FromArgb(10, 88, 202),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 8, 0)
            };
            btnSelectSaveDir.FlatAppearance.BorderColor = Color.FromArgb(158, 197, 254);
            btnSelectSaveDir.Click += (s, e) =>
            {
                using var fbd = new FolderBrowserDialog
                {
                    SelectedPath = GetCleanTargetDir(),
                    Description = "Select Folder to Save Renamed Production Order PDFs"
                };
                if (fbd.ShowDialog() == DialogResult.OK)
                {
                    _cfg.SetTargetDir(fbd.SelectedPath);
                    lblOmsSaveDir.Text = GetCleanTargetDir();
                    UpdateOmsFolderStatus();
                    AppendOmsSaverLog($"📂 Save folder changed to: {GetCleanTargetDir()}");
                }
            };

            var btnOpenSaveDir = new Button
            {
                Text = "↗️ Open Folder",
                AutoSize = true,
                MinimumSize = new Size(125, 34),
                Margin = new Padding(0, 0, 12, 0)
            };
            btnOpenSaveDir.Click += (s, e) =>
            {
                Process.Start(new ProcessStartInfo(GetCleanTargetDir()) { UseShellExecute = true });
            };

            lblOmsSaveDir = new Label
            {
                Text = GetCleanTargetDir(),
                Dock = DockStyle.Fill,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Consolas", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(10, 88, 202)
            };

            lblOmsFolderStatus = new Label
            {
                AutoSize = true,
                Anchor = AnchorStyles.Right,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Padding = new Padding(8, 4, 8, 4),
                Margin = new Padding(8, 0, 0, 0)
            };

            dirGrid.Controls.Add(btnSelectSaveDir, 0, 0);
            dirGrid.Controls.Add(btnOpenSaveDir, 1, 0);
            dirGrid.Controls.Add(lblOmsSaveDir, 2, 0);
            dirGrid.Controls.Add(lblOmsFolderStatus, 3, 0);
            grpSaveDir.Controls.Add(dirGrid);
            layout.Controls.Add(grpSaveDir, 0, 0);
            UpdateOmsFolderStatus();

            // =================================================================
            // ROW 1: SIMPLE, INTUITIVE DOWNLOAD CONTROLS
            // =================================================================
            var grpWatch = new GroupBox
            {
                Text = " 2. Download OMS Emails from Outlook ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 8, 12, 10),
                Margin = new Padding(0, 0, 0, 6)
            };

            var watchBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0)
            };
            watchBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            watchBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var leftWatchGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 2,
                Margin = new Padding(0)
            };
            leftWatchGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            leftWatchGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            leftWatchGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            leftWatchGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblOutlookFolder = new Label
            {
                Text = "Outlook Folder Name:",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 0, 8, 6)
            };

            txtOutlookSubfolder = new TextBox
            {
                Text = string.IsNullOrWhiteSpace(_cfg.Config.OmsOutlookFolder) ? "SAP OMS Prints" : _cfg.Config.OmsOutlookFolder,
                Width = 185,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 2, 0, 6)
            };
            txtOutlookSubfolder.TextChanged += (s, e) => { _cfg.Config.OmsOutlookFolder = txtOutlookSubfolder.Text.Trim(); _cfg.SaveConfig(); };

            chkMarkAsRead = new CheckBox
            {
                Text = "Only download Unread emails (marks as Read when done)",
                Checked = _cfg.Config.OmsUnreadOnly,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(2, 2, 0, 0)
            };
            chkMarkAsRead.CheckedChanged += (s, e) => { _cfg.Config.OmsUnreadOnly = chkMarkAsRead.Checked; _cfg.SaveConfig(); };

            leftWatchGrid.Controls.Add(lblOutlookFolder, 0, 0);
            leftWatchGrid.Controls.Add(txtOutlookSubfolder, 1, 0);
            leftWatchGrid.Controls.Add(chkMarkAsRead, 0, 1);
            leftWatchGrid.SetColumnSpan(chkMarkAsRead, 2);

            var rightWatchFlow = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };

            btnScanOmsNow = new Button
            {
                Text = "📥 Download PDFs Now",
                AutoSize = true,
                MinimumSize = new Size(195, 36),
                Padding = new Padding(12, 0, 12, 0),
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 10, 0)
            };
            btnScanOmsNow.FlatAppearance.BorderSize = 0;
            btnScanOmsNow.Click += async (s, e) => await ScanSapOmsPrintsFolderAsync(isAutoPoll: false);

            btnToggleOmsWatch = new Button
            {
                Text = "🔄 Auto-Download: OFF",
                AutoSize = true,
                MinimumSize = new Size(185, 36),
                Padding = new Padding(10, 0, 10, 0),
                BackColor = Color.FromArgb(241, 245, 249),
                ForeColor = Color.FromArgb(51, 65, 85),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0)
            };
            btnToggleOmsWatch.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnToggleOmsWatch.Click += (s, e) => ToggleOmsWatcher();

            rightWatchFlow.Controls.AddRange(new Control[] { btnScanOmsNow, btnToggleOmsWatch });
            watchBar.Controls.Add(leftWatchGrid, 0, 0);
            watchBar.Controls.Add(rightWatchFlow, 1, 0);
            grpWatch.Controls.Add(watchBar);
            layout.Controls.Add(grpWatch, 0, 1);

            // =================================================================
            // ROW 2: FRIENDLY PLAIN-ENGLISH STATUS BANNER
            // =================================================================
            lblOmsWatchBanner = new Label
            {
                Text = "💡 Click 'Download PDFs Now' to save new OMS emails, or turn ON 'Auto-Download' to save incoming emails automatically.",
                Dock = DockStyle.Fill,
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.DimGray,
                Padding = new Padding(4, 2, 4, 4)
            };
            layout.Controls.Add(lblOmsWatchBanner, 0, 2);

            // =================================================================
            // ROW 3: SAVED & RENAMED PDFs TABLE
            // =================================================================
            dgvOmsSaved = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                ReadOnly = true,
                RowHeadersVisible = false,
                EnableHeadersVisualStyles = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = 32,
                RowTemplate = { Height = 28 },
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                GridColor = Color.FromArgb(225, 228, 232),
                Margin = new Padding(0, 0, 0, 8)
            };
            dgvOmsSaved.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            dgvOmsSaved.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(30, 41, 59);
            dgvOmsSaved.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            dgvOmsSaved.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(241, 245, 249);
            dgvOmsSaved.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(249, 250, 251);

            dgvOmsSaved.Columns.Add(new DataGridViewTextBoxColumn { Name = "SavedTime", HeaderText = "Saved Time", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 165 });
            dgvOmsSaved.Columns.Add(new DataGridViewTextBoxColumn { Name = "OrderNo", HeaderText = "Production Order", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 150 });
            dgvOmsSaved.Columns.Add(new DataGridViewTextBoxColumn { Name = "NewFileName", HeaderText = "Saved PDF File", AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 165 });
            dgvOmsSaved.Columns.Add(new DataGridViewTextBoxColumn { Name = "Material", HeaderText = "Material / Template", FillWeight = 45 });
            dgvOmsSaved.Columns.Add(new DataGridViewTextBoxColumn { Name = "OrigAttachment", HeaderText = "Original Email Attachment", FillWeight = 55 });
            dgvOmsSaved.Columns.Add(new DataGridViewTextBoxColumn { Name = "FullPath", HeaderText = "Path", Visible = false });

            dgvOmsSaved.CellDoubleClick += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                string? path = dgvOmsSaved.Rows[e.RowIndex].Cells["FullPath"].Value?.ToString();
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                    Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            };
            layout.Controls.Add(dgvOmsSaved, 0, 3);

            // =================================================================
            // ROW 4: ACTIVITY LOG
            // =================================================================
            var grpOmsLog = new GroupBox
            {
                Text = " Activity Log ",
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 4, 8, 6),
                Margin = new Padding(0)
            };
            txtOmsLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(248, 249, 250),
                BorderStyle = BorderStyle.None,
                Font = new Font("Consolas", 9f)
            };
            grpOmsLog.Controls.Add(txtOmsLog);
            layout.Controls.Add(grpOmsLog, 0, 4);
        }
        private void UpdateOmsFolderStatus()
        {
            if (lblOmsFolderStatus == null || lblOmsFolderStatus.IsDisposed) return;

            string path = _cfg.GetTargetDir();
            bool isReachable = false;
            try
            {
                isReachable = !string.IsNullOrWhiteSpace(path) && Directory.Exists(path);
            }
            catch { }

            if (isReachable)
            {
                lblOmsFolderStatus.Text = "🟢 Folder Connected";
                lblOmsFolderStatus.ForeColor = Color.FromArgb(15, 81, 50);
                lblOmsFolderStatus.BackColor = Color.FromArgb(209, 231, 221);
            }
            else
            {
                lblOmsFolderStatus.Text = "🔴 Folder Offline";
                lblOmsFolderStatus.ForeColor = Color.FromArgb(132, 32, 41);
                lblOmsFolderStatus.BackColor = Color.FromArgb(248, 215, 218);
            }
        }

        private void ToggleOmsWatcher()
        {
            if (_omsWatchTimer.Enabled)
            {
                _omsWatchTimer.Stop();
                _cfg.Config.AutoDownloadOms = false;
                _cfg.SaveConfig();

                btnToggleOmsWatch.Text = "🔄 Auto-Download: OFF";
                btnToggleOmsWatch.BackColor = Color.FromArgb(241, 245, 249);
                btnToggleOmsWatch.ForeColor = Color.FromArgb(51, 65, 85);
                lblOmsWatchBanner.Text = "⏸️ Auto-Download is OFF. Click 'Download PDFs Now' anytime to fetch new PDFs manually.";
                lblOmsWatchBanner.ForeColor = Color.DimGray;
                AppendOmsSaverLog("⏸️ Turned OFF Auto-Download.");
            }
            else
            {
                _omsWatchTimer.Start();
                _cfg.Config.AutoDownloadOms = true;
                _cfg.SaveConfig();

                btnToggleOmsWatch.Text = "🟢 Auto-Download: ON";
                btnToggleOmsWatch.BackColor = Color.FromArgb(209, 231, 221);
                btnToggleOmsWatch.ForeColor = Color.FromArgb(15, 81, 50);
                lblOmsWatchBanner.Text = $"🟢 Auto-Download is ON — monitoring Outlook folder '{txtOutlookSubfolder.Text.Trim()}' in real time for new unread PDFs...";
                lblOmsWatchBanner.ForeColor = Color.FromArgb(15, 81, 50);
                AppendOmsSaverLog($"🟢 Turned ON Auto-Download (monitoring '{txtOutlookSubfolder.Text.Trim()}' in real time).");
                ScanSapOmsPrintsFolder(isAutoPoll: true);
            }
        }
        private void ScanSapOmsPrintsFolder(bool isAutoPoll) => _ = ScanSapOmsPrintsFolderAsync(isAutoPoll);

        private async Task ScanSapOmsPrintsFolderAsync(bool isAutoPoll)
        {
            if (_isScanningOmsFolder) return;
            _isScanningOmsFolder = true;
            try
            {
                string targetFolderName = txtOutlookSubfolder.Text.Trim();
                if (string.IsNullOrEmpty(targetFolderName))
                    targetFolderName = "SAP OMS Prints";

                string saveDir = GetCleanTargetDir();
                lblOmsSaveDir.Text = saveDir;
                bool onlyUnread = chkMarkAsRead.Checked;
                int savedNewCount = 0;

                // Mode 1: Classic Outlook (OUTLOOK.exe is running)
                Type? outlookType = Process.GetProcessesByName("OUTLOOK").Length > 0
                    ? Type.GetTypeFromProgID("Outlook.Application")
                    : null;

                if (outlookType != null)
                {
                    dynamic outlookApp = Activator.CreateInstance(outlookType)!;
                    dynamic ns = outlookApp.GetNamespace("MAPI");
                    dynamic? omsFolder = FindOutlookOmsFolder(ns, targetFolderName);

                    if (omsFolder == null)
                    {
                        string msg = $"❌ Outlook folder '{targetFolderName}' not found under Inbox or Mailbox.";
                        lblOmsWatchBanner.Text = msg;
                        lblOmsWatchBanner.ForeColor = Color.FromArgb(180, 30, 40);
                        if (!isAutoPoll) AppendOmsSaverLog(msg);
                        return;
                    }

                    dynamic items = onlyUnread ? omsFolder.Items.Restrict("[Unread] = true") : omsFolder.Items;
                    items.Sort("[ReceivedTime]", true);

                    int checkedCount = 0;
                    foreach (dynamic item in items)
                    {
                        if (++checkedCount > 300) break;
                        try
                        {
                            string entryId = (string)(item.EntryID ?? "");
                            if (string.IsNullOrEmpty(entryId) || _savedOmsMailIds.Contains(entryId)) continue;
                            if (item.Attachments == null) continue;
                            int attCount = (int)item.Attachments.Count;
                            if (attCount == 0) continue;

                            DateTime emailTime = DateTime.Now;
                            try { emailTime = (DateTime)item.ReceivedTime; } catch { }

                            bool hadPdf = false;
                            for (int a = 1; a <= attCount; a++)
                            {
                                dynamic att = item.Attachments.Item(a);
                                string origAttName = (string)(att.FileName ?? "");
                                if (!origAttName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) continue;
                                hadPdf = true;

                                string tempFile = Path.Combine(saveDir, $"_tmp_{Guid.NewGuid():N}_{origAttName}");
                                try
                                {
                                    att.SaveAsFile(tempFile);
                                    if (ProcessAndSaveOmsPdf(tempFile, origAttName, saveDir, emailTime))
                                        savedNewCount++;
                                }
                                finally
                                {
                                    if (File.Exists(tempFile)) { try { File.Delete(tempFile); } catch { } }
                                }
                            }

                            if (hadPdf)
                            {
                                _savedOmsMailIds.Add(entryId);
                                if (onlyUnread)
                                {
                                    try { if ((bool)item.UnRead) { item.UnRead = false; item.Save(); } } catch { }
                                }
                            }
                        }
                        catch (Exception innerEx)
                        {
                            AppendOmsSaverLog($"⚠️ Skipped an item: {innerEx.Message}");
                        }
                    }
                }
                // Mode 2: New Outlook (Microsoft Graph API)
                else
                {
                    string token = await OutlookGraphHelper.GetAccessTokenAsync(allowInteractive: !isAutoPoll);
                    string? folderId = await OutlookGraphHelper.FindFolderIdAsync(token, targetFolderName);

                    if (string.IsNullOrEmpty(folderId))
                    {
                        string msg = $"❌ Outlook folder '{targetFolderName}' not found in New Outlook.";
                        lblOmsWatchBanner.Text = msg;
                        lblOmsWatchBanner.ForeColor = Color.FromArgb(180, 30, 40);
                        if (!isAutoPoll) AppendOmsSaverLog(msg);
                        return;
                    }

                    var graphItems = await OutlookGraphHelper.FetchPdfEmailsAsync(token, folderId, onlyUnread);
                    foreach (var g in graphItems)
                    {
                        if (_savedOmsMailIds.Contains(g.MessageId)) continue;

                        string tempFile = Path.Combine(saveDir, $"_tmp_{Guid.NewGuid():N}_{g.FileName}");
                        try
                        {
                            await File.WriteAllBytesAsync(tempFile, g.PdfBytes);
                            if (ProcessAndSaveOmsPdf(tempFile, g.FileName, saveDir, g.ReceivedTime))
                                savedNewCount++;

                            _savedOmsMailIds.Add(g.MessageId);
                            if (onlyUnread && g.IsUnread)
                                await OutlookGraphHelper.MarkAsReadAsync(token, g.MessageId);
                        }
                        finally
                        {
                            if (File.Exists(tempFile)) { try { File.Delete(tempFile); } catch { } }
                        }
                    }
                }

                if (savedNewCount > 0)
                {
                    SaveSavedOmsMailIds();
                    string now12 = DateTime.Now.ToString("hh:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture);
                    lblOmsWatchBanner.Text = $"✅ Saved {savedNewCount} new PDF(s) to '{saveDir}' at {now12}. (Double-click row to open)";
                    lblOmsWatchBanner.ForeColor = Color.FromArgb(15, 81, 50);
                }
                else if (!isAutoPoll)
                {
                    string now12 = DateTime.Now.ToString("hh:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture);
                    lblOmsWatchBanner.Text = $"ℹ️ Checked '{targetFolderName}' at {now12} — no new unsaved OMS PDFs found.";
                    lblOmsWatchBanner.ForeColor = Color.FromArgb(10, 88, 202);
                    AppendOmsSaverLog($"ℹ️ Scanned '{targetFolderName}' — 0 new unsaved PDFs.");
                }
            }
            catch (Exception ex)
            {
                AppendOmsSaverLog($"❌ Outlook Scan Error: {ex.Message}");
                if (!isAutoPoll)
                    MessageBox.Show($"Error scanning Outlook folder:\n\n{ex.Message}", "Outlook Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                _isScanningOmsFolder = false;
            }
        }

        private bool ProcessAndSaveOmsPdf(string tempFile, string origAttName, string saveDir, DateTime emailTime)
        {
            var parsed = PDFOrderExtractor.ExtractOrderData(tempFile);
            string orderNo = (parsed.GetValueOrDefault("prod_order", "") ?? "").Trim();
            string matNo = (parsed.GetValueOrDefault("mat_no", "") ?? "").Trim();
            string tmpl = (parsed.GetValueOrDefault("template_type", "") ?? "").Trim();

            if (string.IsNullOrEmpty(orderNo))
            {
                string raw = parsed.GetValueOrDefault("raw_text", "");
                var m = System.Text.RegularExpressions.Regex.Match(
                    raw,
                    @"Ord\s*No\.?\s*[:\r\n\s]+(\d{6,10})",
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                if (m.Success) orderNo = m.Result("$1").Trim();
            }

            string finalFileName = !string.IsNullOrEmpty(orderNo) ? $"{orderNo}.pdf" : origAttName;
            string finalPath = Path.Combine(saveDir, finalFileName);
            bool overwrote = File.Exists(finalPath);

            File.Move(tempFile, finalPath, overwrite: true);
            try { File.SetLastWriteTime(finalPath, emailTime); } catch { }

            string timeStr = DateTime.Now.ToString("dd-MMM-yyyy, hh:mm tt", System.Globalization.CultureInfo.InvariantCulture);
            string matInfo = string.IsNullOrEmpty(matNo) ? tmpl : $"{matNo} ({tmpl})";

            dgvOmsSaved.Rows.Insert(
                0,
                timeStr,
                string.IsNullOrEmpty(orderNo) ? "Unknown" : orderNo,
                finalFileName,
                matInfo,
                origAttName,
                finalPath);

            AppendOmsSaverLog(overwrote
                ? $"♻️ Overwrote existing file: {origAttName}  -->  {finalFileName}"
                : $"✅ Saved & Renamed: {origAttName}  -->  {finalFileName}");

            return true;
        }

        private dynamic? FindOutlookOmsFolder(dynamic ns, string folderName)
        {
            // 1. Check directly under Inbox (e.g., Inbox -> "SAP OMS Prints")
            dynamic inbox = ns.GetDefaultFolder(6); // olFolderInbox = 6
            try
            {
                foreach (dynamic sub in inbox.Folders)
                {
                    string name = (string)(sub.Name ?? "");
                    if (string.Equals(name.Trim(), folderName, StringComparison.OrdinalIgnoreCase))
                        return sub;
                }
            }
            catch { }

            // 2. Fallback: Check at root level of mailbox (next to Inbox) or nested 1 level deeper
            try
            {
                dynamic root = inbox.Parent;
                foreach (dynamic folder in root.Folders)
                {
                    string name = (string)(folder.Name ?? "");
                    if (string.Equals(name.Trim(), folderName, StringComparison.OrdinalIgnoreCase))
                        return folder;

                    try
                    {
                        foreach (dynamic sub2 in folder.Folders)
                        {
                            string subName = (string)(sub2.Name ?? "");
                            if (string.Equals(subName.Trim(), folderName, StringComparison.OrdinalIgnoreCase))
                                return sub2;
                        }
                    }
                    catch { }
                }
            }
            catch { }

            return null;
        }


        private void AppendOmsSaverLog(string message)
        {
            if (IsDisposed) return;
            string ts = DateTime.Now.ToString("hh:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture);
            txtOmsLog.AppendText($"[{ts}] {message}{Environment.NewLine}");
        }

        private void LoadSavedOmsMailIds()
        {
            try
            {
                if (File.Exists(SAVED_OMS_MAILS_FILE))
                {
                    var list = JsonSerializer.Deserialize<List<string>>(File.ReadAllText(SAVED_OMS_MAILS_FILE));
                    if (list != null)
                        _savedOmsMailIds = new HashSet<string>(list, StringComparer.OrdinalIgnoreCase);
                }
            }
            catch { }
        }

        private void SaveSavedOmsMailIds()
        {
            try
            {
                string json = JsonSerializer.Serialize(_savedOmsMailIds.ToList(), new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(SAVED_OMS_MAILS_FILE, json);
            }
            catch { }
        }

        // =====================================================================
        // OUTLOOK FETCH & PDF LOADING LOGIC (TAB 1)
        // =====================================================================
        private void FetchFromOutlook()
        {
            RunWithLoading("Connecting to Outlook and fetching PDF...", () =>
            {
                try
                {
                    Type? outlookType = Type.GetTypeFromProgID("Outlook.Application");
                    if (outlookType == null)
                    {
                        ShowStatus("❌ Microsoft Outlook is not installed on this computer.", true);
                        return;
                    }

                    dynamic outlookApp = Activator.CreateInstance(outlookType)!;
                    dynamic ns = outlookApp.GetNamespace("MAPI");
                    dynamic? targetMail = null;

                    try
                    {
                        dynamic? explorer = outlookApp.ActiveExplorer();
                        if (explorer != null && explorer.Selection != null && explorer.Selection.Count > 0)
                        {
                            dynamic selItem = explorer.Selection.Item(1);
                            if (HasPdfAttachment(selItem))
                                targetMail = selItem;
                        }
                    }
                    catch { }

                    if (targetMail == null)
                    {
                        dynamic inbox = ns.GetDefaultFolder(6); // 6 = olFolderInbox
                        dynamic items = inbox.Items;
                        items.Sort("[ReceivedTime]", true);

                        int checkedCount = 0;
                        foreach (dynamic item in items)
                        {
                            checkedCount++;
                            if (checkedCount > 150) break;

                            try
                            {
                                string subj = (string)(item.Subject ?? "");
                                string body = (string)(item.Body ?? "");

                                bool isOmsEmail = subj.Contains("OMS Print-to-File", StringComparison.OrdinalIgnoreCase) ||
                                                  body.Contains("Bosch OMS Print-to-File", StringComparison.OrdinalIgnoreCase) ||
                                                  body.Contains("OMS Print-to-File Result", StringComparison.OrdinalIgnoreCase);

                                if (HasPdfAttachment(item, isOmsEmail))
                                {
                                    targetMail = item;
                                    break;
                                }
                            }
                            catch { }
                        }
                    }

                    if (targetMail == null)
                    {
                        ShowStatus("❌ No OMS Print-to-File email with a PDF attachment found in Outlook.", true);
                        return;
                    }

                    try { _currentMailEntryId = (string)(targetMail.EntryID ?? ""); } catch { _currentMailEntryId = ""; }

                    string saveDir = GetCleanTargetDir();
                    string savedPdfPath = "";

                    int attCount = (int)targetMail.Attachments.Count;
                    for (int i = 1; i <= attCount; i++)
                    {
                        dynamic att = targetMail.Attachments.Item(i);
                        string attName = (string)(att.FileName ?? "");
                        if (attName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                        {
                            savedPdfPath = Path.Combine(saveDir, attName);
                            att.SaveAsFile(savedPdfPath);
                            break;
                        }
                    }

                    if (string.IsNullOrEmpty(savedPdfPath) || !File.Exists(savedPdfPath))
                    {
                        ShowStatus("❌ Failed to save PDF attachment from Outlook.", true);
                        return;
                    }

                    LoadPdfFile(savedPdfPath);

                    string prodOrd = txtProdOrder.Text.Trim();
                    if (!string.IsNullOrEmpty(prodOrd))
                    {
                        string cleanPath = Path.Combine(saveDir, $"Production_Order_{prodOrd}.pdf");
                        if (!string.Equals(savedPdfPath, cleanPath, StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                if (File.Exists(cleanPath)) File.Delete(cleanPath);
                                File.Move(savedPdfPath, cleanPath);
                                _currentPdfPath = cleanPath;
                            }
                            catch { }
                        }
                    }

                    ShowStatus($"✅ Fetched from Outlook: {Path.GetFileName(_currentPdfPath)}");
                }
                catch (Exception ex)
                {
                    ShowStatus($"❌ Outlook Error: {ex.Message}", true);
                    MessageBox.Show($"Could not fetch from Outlook:\n\n{ex.Message}\n\nPlease make sure Outlook is open.", "Outlook Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            });
        }

        private bool HasPdfAttachment(dynamic mailItem, bool isOmsEmail = true)
        {
            try
            {
                if (mailItem == null || mailItem.Attachments == null) return false;
                int count = (int)mailItem.Attachments.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic att = mailItem.Attachments.Item(i);
                    string fileName = (string)(att.FileName ?? "");
                    if (fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                    {
                        if (isOmsEmail || fileName.StartsWith("PRP.", StringComparison.OrdinalIgnoreCase))
                            return true;
                    }
                }
            }
            catch { }
            return false;
        }

        private void LoadPdfFile(string filePath)
        {
            // Flush any pending edits on the previous order before switching
            if (_fieldSaveDebounceTimer != null && _fieldSaveDebounceTimer.Enabled)
            {
                _fieldSaveDebounceTimer.Stop();
                SaveCurrentFieldsToNetwork();
            }

            _isLoadingPdfFields = true;
            try
            {
                _currentPdfPath = Path.GetFullPath(filePath);
                btnOpenPdf.Enabled = btnReportBug.Enabled = true;

                var data = PDFOrderExtractor.ExtractOrderData(_currentPdfPath);
                _templateType = data.GetValueOrDefault("template_type", "UNKNOWN");
                UpdateTemplateFieldVisibility();

                lblPdfStatus.Text = $"Template: {_templateType}";
                lblPdfStatus.ForeColor = _templateType != "UNKNOWN" ? Color.Green : Color.Red;

                txtProdOrder.Text = data.GetValueOrDefault("prod_order", "");
                txtMatNo.Text = data.GetValueOrDefault("mat_no", "");
                txtSalesOrder.Text = data.GetValueOrDefault("sales_order", "");
                txtItemNo.Text = data.GetValueOrDefault("item_no", "");
                txtCustomerPo.Text = data.GetValueOrDefault("customer_po", "");
                txtCustMat.Text = data.GetValueOrDefault("cust_mat_no", "");
                txtCustJob.Text = data.GetValueOrDefault("cust_job_no", "");

                string memoryFile = SharedFieldMemoryService.GetMemoryFilePath(
                    data.GetValueOrDefault("prod_order", ""),
                    _currentPdfPath);
                bool hasSavedMemory = !string.IsNullOrEmpty(memoryFile) && File.Exists(memoryFile);

                if (hasSavedMemory)
                {
                    txtPrintCopies.Text = data.GetValueOrDefault("print_copies", "1");
                    txtOrderQty.Text = data.GetValueOrDefault("order_qty", "0001");
                }
                else
                {
                    int.TryParse(data.GetValueOrDefault("order_qty", "1"), out int rawQty);
                    int.TryParse(data.GetValueOrDefault("print_copies", "1"), out int printQty);
                    int total = Math.Max(Math.Max(rawQty, printQty), 1);

                    txtPrintCopies.Text = "1";
                    txtOrderQty.Text = total.ToString("D4");
                }

                if (data.TryGetValue("customer_short", out string? savedShort) && !string.IsNullOrWhiteSpace(savedShort))
                    txtCustomerShort.Text = savedShort;
                else
                    txtCustomerShort.Text = _lookup.LookupCompanyShort(data.GetValueOrDefault("customer_name", ""));

                txtBsSize.Text = data.GetValueOrDefault("bs_size", "");
                txtBsLength.Text = data.GetValueOrDefault("bs_length", "");
                txtRunnerBlk.Text = data.GetValueOrDefault("runner_blk_qty", "");
                txtRailLength.Text = data.GetValueOrDefault("rail_length", "");
                txtT1Length.Text = data.GetValueOrDefault("t1_length", "");

                if (data.TryGetValue("use_cln", out string? savedUseCln) && bool.TryParse(savedUseCln, out bool parsedUseCln))
                    chkUseCln.Checked = parsedUseCln;

                if (data.TryGetValue("cln_text", out string? savedClnText) && !string.IsNullOrEmpty(savedClnText))
                    txtClnText.Text = savedClnText;

                ShowStatus(hasSavedMemory
                    ? $"Loaded: {Path.GetFileName(_currentPdfPath)} (Restored shared network edits)"
                    : $"Loaded: {Path.GetFileName(_currentPdfPath)}");
            }
            finally
            {
                _isLoadingPdfFields = false;
            }
        }

        private void ReportParsingBug()
        {
            if (string.IsNullOrEmpty(_currentPdfPath) || !File.Exists(_currentPdfPath))
            {
                ShowStatus("❌ Please click a PDF order in the table first before reporting a bug.", true);
                return;
            }

            try
            {
                Type? outlookType = Type.GetTypeFromProgID("Outlook.Application");
                if (outlookType == null)
                {
                    ShowStatus("❌ Microsoft Outlook is not installed.", true);
                    return;
                }

                dynamic outlookApp = Activator.CreateInstance(outlookType)!;
                dynamic draftMail = outlookApp.CreateItem(0); // 0 = olMailItem

                // Always attach the EXACT selected Production Order PDF from the folder (e.g. 21830154.pdf)
                draftMail.Attachments.Add(_currentPdfPath);

                string ordText = string.IsNullOrWhiteSpace(txtProdOrder.Text)
                    ? Path.GetFileNameWithoutExtension(_currentPdfPath)
                    : txtProdOrder.Text.Trim();

                draftMail.To = "Jingyu.Hu@boschrexroth.com.sg";
                draftMail.Subject = $"[Parsing Bug Report] Production Order: {ordText} (Template: {_templateType})";

                draftMail.Body =
                    "Hi Jingyu,\r\n\r\n" +
                    "Please check the attached Production Order PDF. The label application encountered a parsing issue:\r\n\r\n" +
                    $"- PDF File: {Path.GetFileName(_currentPdfPath)}\r\n" +
                    $"- Detected Template: {_templateType}\r\n" +
                    $"- Prod Order: {txtProdOrder.Text}\r\n" +
                    $"- Material No: {txtMatNo.Text}\r\n" +
                    $"- Sales Order / Item: {txtSalesOrder.Text} / {txtItemNo.Text}\r\n" +
                    $"- Customer (Short): {txtCustomerShort.Text}\r\n" +
                    $"- Customer PO: {txtCustomerPo.Text}\r\n" +
                    $"- Customer Mat / Job: {txtCustMat.Text} / {txtCustJob.Text}\r\n\r\n" +
                    "Issue Description:\r\n" +
                    "[Please describe what field is wrong, missing, or needs a new template]\r\n";

                // Display the draft email and bring the Outlook Inspector window to the front!
                draftMail.Display(false);
                try
                {
                    dynamic inspector = draftMail.GetInspector;
                    inspector.Activate();
                }
                catch { }

                ShowStatus($"📧 Draft bug report opened in Outlook with {Path.GetFileName(_currentPdfPath)} attached.");
            }
            catch (Exception ex)
            {
                ShowStatus($"❌ Failed to draft bug report email: {ex.Message}", true);
                MessageBox.Show($"Could not create Outlook draft:\n\n{ex.Message}", "Outlook Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }


        private void UpdateTemplateFieldVisibility()
        {
            string tmpl = _templateType.ToUpperInvariant();
            bool isBs = tmpl.Contains("BALL SCREW");
            bool isRail = tmpl.Contains("MINIATURE RAIL") || tmpl.Contains("B.GUIDE RAIL") || tmpl.Contains("BALL GUIDE") || tmpl.Contains("MINI GUI.RAIL");

            var grid = (TableLayoutPanel)txtCustJob.Parent!;
            grid.SuspendLayout();

            Control[] dynamicCtrls = { lblBsSize, txtBsSize, lblBsLength, txtBsLength, lblRunnerBlk, txtRunnerBlk, lblRailLength, txtRailLength, lblT1Length, txtT1Length };
            foreach (var c in dynamicCtrls)
            {
                grid.Controls.Remove(c);
                c.Visible = false;
            }

            if (isBs)
            {
                grid.Controls.Add(lblBsSize, 0, 6);
                grid.Controls.Add(txtBsSize, 1, 6);
                grid.Controls.Add(lblBsLength, 2, 6);
                grid.Controls.Add(txtBsLength, 3, 6);
                lblBsSize.Visible = txtBsSize.Visible = lblBsLength.Visible = txtBsLength.Visible = true;
            }
            else if (isRail)
            {
                grid.Controls.Add(lblRunnerBlk, 0, 6);
                grid.Controls.Add(txtRunnerBlk, 1, 6);
                grid.Controls.Add(lblRailLength, 2, 6);
                grid.Controls.Add(txtRailLength, 3, 6);
                grid.Controls.Add(lblT1Length, 0, 7);
                grid.Controls.Add(txtT1Length, 1, 7);
                lblRunnerBlk.Visible = txtRunnerBlk.Visible = lblRailLength.Visible = txtRailLength.Visible = lblT1Length.Visible = txtT1Length.Visible = true;
            }
            grid.ResumeLayout(true);
        }
        private void OpenEmbeddedNlblInZebraDesigner()
        {
            string[] allTemplates =
            {
                "B.GUIDE RAIL CS",
                "B.GUIDE RAIL NRII",
                "BALL GUIDE",
                "BALL SCREW ASSEMB.",
                "MINI GUI.RAIL NRII",
                "MINIATURE RAIL SET"
            };

            string targetTemplate = _templateType;
            bool resetToDefault = false;

            // Show picker if UNKNOWN / no PDF selected (also includes an optional 'Reset to Default' checkbox)
            if (string.IsNullOrWhiteSpace(targetTemplate) ||
                targetTemplate == "UNKNOWN" ||
                targetTemplate == "Auto-detecting..." ||
                !allTemplates.Contains(targetTemplate, StringComparer.OrdinalIgnoreCase))
            {
                using var picker = new Form
                {
                    Text = "Select ZebraDesigner Template (.nlbl)",
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    MinimumSize = new Size(420, 0),
                    StartPosition = FormStartPosition.CenterParent,
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    MaximizeBox = false,
                    MinimizeBox = false,
                    Font = new Font("Segoe UI", 9.5f)
                };

                var dlgLayout = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(18, 14, 18, 16),
                    ColumnCount = 1,
                    RowCount = 4
                };
                dlgLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

                var lbl = new Label
                {
                    Text = "Choose a label template to open in ZebraDesigner:",
                    AutoSize = true,
                    Margin = new Padding(0, 0, 0, 10)
                };

                var cmb = new ComboBox
                {
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Dock = DockStyle.Fill,
                    Margin = new Padding(0, 0, 0, 8)
                };
                cmb.Items.AddRange(allTemplates);
                cmb.SelectedIndex = 0;

                var chkReset = new CheckBox
                {
                    Text = "Restore factory default embedded template (discard saved edits)",
                    AutoSize = true,
                    ForeColor = Color.DimGray,
                    Margin = new Padding(0, 0, 0, 12)
                };

                var btnOk = new Button
                {
                    Text = "✏️ Open in ZebraDesigner",
                    DialogResult = DialogResult.OK,
                    AutoSize = true,
                    MinimumSize = new Size(210, 36),
                    Padding = new Padding(14, 0, 14, 0),
                    Anchor = AnchorStyles.None,
                    BackColor = Color.FromArgb(25, 135, 84),
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                    FlatStyle = FlatStyle.Flat,
                    Margin = new Padding(0)
                };
                btnOk.FlatAppearance.BorderSize = 0;

                dlgLayout.Controls.Add(lbl, 0, 0);
                dlgLayout.Controls.Add(cmb, 0, 1);
                dlgLayout.Controls.Add(chkReset, 0, 2);
                dlgLayout.Controls.Add(btnOk, 0, 3);

                picker.Controls.Add(dlgLayout);
                picker.AcceptButton = btnOk;

                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;

                targetTemplate = cmb.Text;
                resetToDefault = chkReset.Checked;
            }

            try
            {
                // 1. On your Dev PC: if the actual project source .nlbl file exists (up from bin\Debug\...),
                //    open that source file directly so pressing Save in ZebraDesigner updates your embedded source file!
                string? devSourceNlbl = FindProjectSourceNlbl(targetTemplate);
                if (!string.IsNullOrEmpty(devSourceNlbl) && File.Exists(devSourceNlbl) && !resetToDefault)
                {
                    Process.Start(new ProcessStartInfo(devSourceNlbl) { UseShellExecute = true });
                    ShowStatus($"✏️ Opened project template '{Path.GetFileName(devSourceNlbl)}' — saving in ZebraDesigner updates your project file!");
                    return;
                }

                // 2. On Published PCs (or if resetting): use a permanent folder next to the .exe
                //    Only extract from Embedded Resource the FIRST time (when !File.Exists), so user's saved edits persist forever!
                string persistentDir = Path.Combine(AppContext.BaseDirectory, "ZebraDesigner Templates");
                Directory.CreateDirectory(persistentDir);
                string persistentNlblPath = Path.Combine(persistentDir, $"{targetTemplate}.nlbl");

                if (!File.Exists(persistentNlblPath) || resetToDefault)
                {
                    var asm = System.Reflection.Assembly.GetExecutingAssembly();
                    var resources = asm.GetManifestResourceNames();

                    string norm = targetTemplate.Replace(' ', '_');
                    string? matchedRes = resources.FirstOrDefault(r =>
                        r.EndsWith($".{targetTemplate}.nlbl", StringComparison.OrdinalIgnoreCase) ||
                        r.EndsWith($".{targetTemplate} .nlbl", StringComparison.OrdinalIgnoreCase) ||
                        r.EndsWith($".{norm}.nlbl", StringComparison.OrdinalIgnoreCase) ||
                        r.EndsWith($".{norm}_.nlbl", StringComparison.OrdinalIgnoreCase));

                    if (matchedRes == null)
                    {
                        MessageBox.Show(
                            $"Embedded resource '{targetTemplate}.nlbl' was not found.\n\n" +
                            "Please make sure the .nlbl file has Build Action = 'Embedded Resource'.",
                            "Template Not Found",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                        return;
                    }

                    using Stream? resStream = asm.GetManifestResourceStream(matchedRes);
                    if (resStream == null)
                    {
                        ShowStatus($"❌ Could not read embedded '{targetTemplate}.nlbl'.", true);
                        return;
                    }
                    using var fs = new FileStream(persistentNlblPath, FileMode.Create, FileAccess.Write, FileShare.ReadWrite);
                    resStream.CopyTo(fs);
                }

                Process.Start(new ProcessStartInfo(persistentNlblPath) { UseShellExecute = true });
                ShowStatus($"✏️ Opened '{targetTemplate}.nlbl' in ZebraDesigner (any saved changes are kept permanently).");
            }
            catch (Exception ex)
            {
                ShowStatus($"❌ Failed to open ZebraDesigner: {ex.Message}", true);
                MessageBox.Show($"Could not launch ZebraDesigner:\n\n{ex.Message}", "ZebraDesigner Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static string? FindProjectSourceNlbl(string templateName)
        {
            try
            {
                // Walk up from bin\Debug\netX-windows to locate the project's Template\ folder on Dev PC
                DirectoryInfo? dir = new DirectoryInfo(AppContext.BaseDirectory);
                for (int i = 0; i < 5 && dir != null; i++, dir = dir.Parent)
                {
                    string templateRoot = Path.Combine(dir.FullName, "Template");
                    if (Directory.Exists(templateRoot))
                    {
                        var found = Directory.GetFiles(templateRoot, "*.nlbl", SearchOption.AllDirectories)
                            .FirstOrDefault(f =>
                                string.Equals(Path.GetFileNameWithoutExtension(f).Trim(), templateName, StringComparison.OrdinalIgnoreCase));
                        if (found != null) return found;
                    }
                }
            }
            catch { }
            return null;
        }


        private void OpenCurrentPdf()
        {
            if (!string.IsNullOrEmpty(_currentPdfPath) && File.Exists(_currentPdfPath))
                Process.Start(new ProcessStartInfo(_currentPdfPath) { UseShellExecute = true });
            else
                ShowStatus("❌ No valid PDF is currently loaded.", true);
        }

        private void SwapQtyMode()
        {
            if (int.TryParse(txtPrintCopies.Text.Trim(), out int copies) && int.TryParse(txtOrderQty.Text.Trim(), out int textQty))
            {
                if (copies == 1 && textQty > 1) { txtPrintCopies.Text = textQty.ToString(); txtOrderQty.Text = "0001"; }
                else if (copies > 1 && textQty == 1) { txtPrintCopies.Text = "1"; txtOrderQty.Text = copies.ToString("D4"); }
                else { txtPrintCopies.Text = textQty.ToString(); txtOrderQty.Text = copies.ToString("D4"); }
            }
        }

        private (string? zpl, string? err) BuildCurrentZpl()
        {
            if (!int.TryParse(txtPrintCopies.Text.Trim(), out int copies))
                return (null, "Invalid Copies amount.");

            var fields = new Dictionary<string, string>
            {
                ["fd_num"] = lblFdMonth.Text,
                ["prod_order"] = txtProdOrder.Text,
                ["sales_order"] = txtSalesOrder.Text,
                ["item_no"] = txtItemNo.Text,
                ["customer_short"] = txtCustomerShort.Text,
                ["mat_no"] = txtMatNo.Text,
                ["customer_po"] = txtCustomerPo.Text,
                ["cust_mat_no"] = txtCustMat.Text,
                ["cust_job_no"] = txtCustJob.Text,
                ["order_qty"] = txtOrderQty.Text,
                ["runner_blk_qty"] = txtRunnerBlk.Text,
                ["rail_length"] = txtRailLength.Text,
                ["t1_length"] = txtT1Length.Text,
                ["bs_size"] = txtBsSize.Text,
                ["bs_length"] = txtBsLength.Text
            };

            return ZPLGenerator.GenerateFromTemplate(_templateType, _cfg.GetTemplateDir(), fields, copies, chkUseCln.Checked, txtClnText.Text);
        }

        private void ApplyPdfSearchFilter()
        {
            if (dgvSavedPdfs == null || dgvSavedPdfs.IsDisposed) return;

            string rawQuery = (txtSearchPdf?.Text ?? "").Trim();
            string cleanQuery = rawQuery.TrimStart('0'); // Supports SAP barcodes with leading zeros like 000022841596!
            if (string.IsNullOrEmpty(cleanQuery) && !string.IsNullOrEmpty(rawQuery))
                cleanQuery = rawQuery;

            DataGridViewRow? exactMatchRow = null;
            var visibleRows = new List<DataGridViewRow>();

            foreach (DataGridViewRow r in dgvSavedPdfs.Rows)
            {
                string ord = (r.Cells["OrderNo"].Value?.ToString() ?? "").Trim();
                string cleanOrd = ord.TrimStart('0');

                bool isMatch = string.IsNullOrEmpty(cleanQuery) ||
                               ord.Contains(rawQuery, StringComparison.OrdinalIgnoreCase) ||
                               cleanOrd.Contains(cleanQuery, StringComparison.OrdinalIgnoreCase);

                r.Visible = isMatch;
                if (isMatch)
                {
                    visibleRows.Add(r);
                    if (!string.IsNullOrEmpty(cleanQuery) &&
                        (string.Equals(ord, rawQuery, StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(cleanOrd, cleanQuery, StringComparison.OrdinalIgnoreCase)))
                    {
                        exactMatchRow = r;
                    }
                }
            }

            // Auto-select when an exact barcode match is found OR only 1 matching order remains!
            if (!string.IsNullOrEmpty(cleanQuery))
            {
                DataGridViewRow? targetRow = exactMatchRow ?? (visibleRows.Count == 1 ? visibleRows.ElementAt(0) : null);
                if (targetRow != null)
                {
                    foreach (DataGridViewRow r in dgvSavedPdfs.Rows)
                        r.Cells["SelectPrint"].Value = ReferenceEquals(r, targetRow);

                    dgvSavedPdfs.ClearSelection();
                    targetRow.Selected = true;

                    string? pdfPath = targetRow.Cells["FilePath"].Value?.ToString();
                    if (!string.IsNullOrEmpty(pdfPath) &&
                        File.Exists(pdfPath) &&
                        !string.Equals(_currentPdfPath, pdfPath, StringComparison.OrdinalIgnoreCase))
                    {
                        LoadPdfFile(pdfPath);
                    }
                }
            }
        }

        private FileSystemWatcher? _pdfFolderWatcher;
        private System.Windows.Forms.Timer? _pdfRefreshDebounceTimer;

        private void TogglePdfAutoRefresh()
        {
            bool turnOn = !_cfg.Config.AutoRefreshPdfs;
            _cfg.Config.AutoRefreshPdfs = turnOn;
            _cfg.SaveConfig();

            btnAutoRefreshToggle.Text = turnOn ? "🟢 Auto-Refresh: ON" : "⏸️ Auto-Refresh: OFF";
            btnAutoRefreshToggle.BackColor = turnOn ? Color.FromArgb(209, 231, 221) : Color.FromArgb(241, 245, 249);
            btnAutoRefreshToggle.ForeColor = turnOn ? Color.FromArgb(15, 81, 50) : Color.FromArgb(51, 65, 85);
            btnAutoRefreshToggle.FlatAppearance.BorderColor = turnOn ? Color.FromArgb(163, 207, 187) : Color.FromArgb(203, 213, 225);

            if (turnOn)
            {
                RefreshSavedPdfTable(); // Immediately catch up on any new PDFs & arm the watcher
                ShowStatus("🟢 PDF Folder Auto-Refresh is ON.");
            }
            else
            {
                if (_pdfFolderWatcher != null)
                    _pdfFolderWatcher.EnableRaisingEvents = false;
                ShowStatus("⏸️ PDF Folder Auto-Refresh paused.");
            }
        }

        private void QueueLivePdfRefresh(string? fileName)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (!string.IsNullOrEmpty(fileName) &&
                fileName.StartsWith("_tmp_", StringComparison.OrdinalIgnoreCase))
                return;

            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed) return;
                    if (_pdfRefreshDebounceTimer == null)
                    {
                        _pdfRefreshDebounceTimer = new System.Windows.Forms.Timer { Interval = 350 };
                        _pdfRefreshDebounceTimer.Tick += (s, e) =>
                        {
                            _pdfRefreshDebounceTimer.Stop();
                            RefreshSavedPdfTable();
                        };
                    }
                    _pdfRefreshDebounceTimer.Stop();
                    _pdfRefreshDebounceTimer.Start();
                }));
            }
            catch { }
        }

        private void EnsurePdfFolderWatcher()
        {
            try
            {
                if (!_cfg.Config.AutoRefreshPdfs)
                {
                    if (_pdfFolderWatcher != null)
                        _pdfFolderWatcher.EnableRaisingEvents = false;
                    return;
                }

                string folder = GetCleanTargetDir();
                if (_pdfFolderWatcher != null &&
                    string.Equals(_pdfFolderWatcher.Path, folder, StringComparison.OrdinalIgnoreCase))
                {
                    _pdfFolderWatcher.EnableRaisingEvents = true;
                    return;
                }

                _pdfFolderWatcher?.Dispose();
                _pdfFolderWatcher = new FileSystemWatcher(folder, "*.pdf")
                {
                    NotifyFilter = NotifyFilters.FileName,
                    IncludeSubdirectories = false,
                    EnableRaisingEvents = true
                };

                _pdfFolderWatcher.Created += (s, e) => QueueLivePdfRefresh(e.Name);
                _pdfFolderWatcher.Deleted += (s, e) => QueueLivePdfRefresh(e.Name);
                _pdfFolderWatcher.Renamed += (s, e) => QueueLivePdfRefresh(e.Name);
            }
            catch { }
        }
        private string GetReleaseDateForOrder(string orderNo)
        {
            if (string.IsNullOrWhiteSpace(orderNo)) return "";

            string cleanOrder = orderNo.Trim().TrimStart('0');
            string rawDate = _lookup.LookupReleaseDate(orderNo);

            if (string.IsNullOrEmpty(rawDate) && dgvBatchOrders != null && !dgvBatchOrders.IsDisposed)
            {
                foreach (DataGridViewRow r in dgvBatchOrders.Rows)
                {
                    if (r.IsNewRow) continue;
                    string batchOrd = (r.Cells["OrderNo"].Value?.ToString() ?? "").Trim();
                    if (string.Equals(batchOrd, orderNo.Trim(), StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(batchOrd.TrimStart('0'), cleanOrder, StringComparison.OrdinalIgnoreCase))
                    {
                        rawDate = r.Cells["Release"].Value?.ToString()?.Trim() ?? "";
                        break;
                    }
                }
            }

            if (DateTime.TryParse(rawDate, out DateTime dt))
                return dt.ToString("dd-MMM-yyyy", System.Globalization.CultureInfo.InvariantCulture);

            return rawDate;
        }
        private void RefreshSavedPdfTable()
        {
            if (dgvSavedPdfs == null || dgvSavedPdfs.IsDisposed) return;
            UpdatePrintFolderStatus();
            EnsurePdfFolderWatcher();
            string folder = GetCleanTargetDir();
            var previouslyChecked = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var previousStatus = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            dgvSavedPdfs.Rows.Clear();

            var pdfFiles = Directory.GetFiles(folder, "*.pdf")
                .Where(f => !Path.GetFileName(f).StartsWith("_tmp_", StringComparison.OrdinalIgnoreCase))
                .OrderByDescending(File.GetLastWriteTime)
                .ToList();

            foreach (string file in pdfFiles)
            {
                string rawName = Path.GetFileNameWithoutExtension(file);
                string orderDisplay = rawName.StartsWith("Production_Order_", StringComparison.OrdinalIgnoreCase)
                    ? rawName.Substring("Production_Order_".Length)
                    : rawName;

                bool chk = previouslyChecked.Contains(file);
                string releaseDate = GetReleaseDateForOrder(orderDisplay);
                string st = previousStatus.TryGetValue(file, out string? savedSt) ? savedSt : "Ready";
                dgvSavedPdfs.Rows.Add(chk, orderDisplay, releaseDate, st, file);
            }

            ApplyPdfSearchFilter();
            ShowStatus($"📂 Loaded {pdfFiles.Count} PDF order(s) from folder.");
        }

        private void UpdatePrintFolderStatus()
        {
            if (lblPrintFolderStatus == null || lblPrintFolderStatus.IsDisposed) return;

            string path = _cfg.GetTargetDir();
            bool isReachable = false;
            try
            {
                isReachable = !string.IsNullOrWhiteSpace(path) && Directory.Exists(path);
            }
            catch { }

            if (isReachable)
            {
                lblPrintFolderStatus.Text = "🟢 Folder Connected";
                lblPrintFolderStatus.ForeColor = Color.FromArgb(15, 81, 50);
                lblPrintFolderStatus.BackColor = Color.FromArgb(209, 231, 221);
            }
            else
            {
                lblPrintFolderStatus.Text = "🔴 Folder Offline";
                lblPrintFolderStatus.ForeColor = Color.FromArgb(132, 32, 41);
                lblPrintFolderStatus.BackColor = Color.FromArgb(248, 215, 218);
            }
        }
        private void UpdatePrintTabScannerStatus()
        {
            if (_lblPrintTabScannerStatus == null || _lblPrintTabScannerStatus.IsDisposed) return;

            bool connected = UsbScannerMonitor.IsReceiverConnected(_cfg.Config.ScannerHardwareId);
            string batteryInfo = _cfg.Config.LastBatteryCheckTime.HasValue && !string.IsNullOrWhiteSpace(_cfg.Config.LastBatteryText)
                ? $" | 🔋 {_cfg.Config.LastBatteryText} ({_cfg.Config.LastBatteryCheckTime:dd/MM HH:mm})"
                : "";

            if (connected)
            {
                _lblPrintTabScannerStatus.Text = $"🟢 Scanner: Connected{batteryInfo}";
                _lblPrintTabScannerStatus.ForeColor = Color.FromArgb(15, 81, 50);
                _lblPrintTabScannerStatus.BackColor = Color.FromArgb(209, 231, 221);
            }
            else
            {
                _lblPrintTabScannerStatus.Text = $"🔴 Scanner: Disconnected{batteryInfo}";
                _lblPrintTabScannerStatus.ForeColor = Color.FromArgb(132, 32, 41);
                _lblPrintTabScannerStatus.BackColor = Color.FromArgb(248, 215, 218);
            }
        }
        private void PrintSelectedOrCurrentLabels()
        {
            string zebraPrinter = cmbZebraPrinter.Text.Trim();
            if (string.IsNullOrEmpty(zebraPrinter))
            {
                ShowStatus("❌ Please select a Zebra printer first.", true);
                return;
            }

            // Ensure any pending field edits are flushed to network memory first
            if (_fieldSaveDebounceTimer != null && _fieldSaveDebounceTimer.Enabled)
            {
                _fieldSaveDebounceTimer.Stop();
                SaveCurrentFieldsToNetwork();
            }

            var checkedRows = dgvSavedPdfs.Rows.Cast<DataGridViewRow>()
                .Where(r => Convert.ToBoolean(r.Cells["SelectPrint"].Value ?? false))
                .ToList();

            // Case 1: Only 0 or 1 row checked AND it matches the currently loaded preview -> use user's editable form values!
            if (checkedRows.Count == 0)
            {
                if (string.IsNullOrWhiteSpace(txtProdOrder.Text))
                {
                    ShowStatus("❌ Please tick at least one order in the PDF table first.", true);
                    return;
                }

                var (zplCur, errCur) = BuildCurrentZpl();
                if (errCur != null || zplCur == null)
                {
                    ShowStatus($"❌ Error: {errCur}", true);
                    return;
                }

                var (okCur, msgCur) = PrinterService.SendZpl(zebraPrinter, zplCur);
                if (okCur)
                {
                    PrintAnalyticsService.LogPrint(txtProdOrder.Text, _templateType, int.TryParse(txtPrintCopies.Text, out int c1) ? c1 : 1);
                    ShowStatus("✅ Zebra Labels sent to printer.");
                }
                else ShowStatus($"❌ Print Error: {msgCur}", true);
                return;
            }

            if (checkedRows.Count == 1 &&
                string.Equals(checkedRows.ElementAt(0).Cells["FilePath"].Value?.ToString(), _currentPdfPath, StringComparison.OrdinalIgnoreCase))
            {
                var (zplSingle, errSingle) = BuildCurrentZpl();
                if (errSingle != null || zplSingle == null)
                {
                    checkedRows.ElementAt(0).Cells["PrintState"].Value = "Template Err ❌";
                    ShowStatus($"❌ {errSingle}", true);
                    return;
                }

                var (okSingle, msgSingle) = PrinterService.SendZpl(zebraPrinter, zplSingle);
                if (okSingle)
                {
                    PrintAnalyticsService.LogPrint(txtProdOrder.Text, _templateType, int.TryParse(txtPrintCopies.Text, out int c2) ? c2 : 1);
                    checkedRows.ElementAt(0).Cells["PrintState"].Value = "Printed ✅";
                    checkedRows.ElementAt(0).Cells["SelectPrint"].Value = false;
                    ShowStatus($"✅ Printed ZPL label for Order {txtProdOrder.Text}.");
                }
                else
                {
                    checkedRows.ElementAt(0).Cells["PrintState"].Value = "Print Err ❌";
                    ShowStatus($"❌ Print Error: {msgSingle}", true);
                }
                return;
            }

            // Case 2: Multiple rows checked -> Batch extract & print ZPL labels for every checked PDF!
            int printed = 0, failed = 0;
            string fdMonth = lblFdMonth.Text;

            foreach (var row in checkedRows)
            {
                string pdfPath = row.Cells["FilePath"].Value?.ToString() ?? "";
                if (string.IsNullOrEmpty(pdfPath) || !File.Exists(pdfPath))
                {
                    row.Cells["PrintState"].Value = "Missing ❌";
                    failed++;
                    continue;
                }

                var data = PDFOrderExtractor.ExtractOrderData(pdfPath);
                string tmpl = data.GetValueOrDefault("template_type", "UNKNOWN");

                string memFile = SharedFieldMemoryService.GetMemoryFilePath(data.GetValueOrDefault("prod_order", ""), pdfPath);
                bool hasMem = !string.IsNullOrEmpty(memFile) && File.Exists(memFile);

                int copiesToPrint = 1;
                string orderQtyStr;
                if (hasMem)
                {
                    if (!int.TryParse(data.GetValueOrDefault("print_copies", "1"), out copiesToPrint) || copiesToPrint < 1)
                        copiesToPrint = 1;
                    orderQtyStr = data.GetValueOrDefault("order_qty", "0001");
                }
                else
                {
                    int.TryParse(data.GetValueOrDefault("order_qty", "1"), out int rawQty);
                    int.TryParse(data.GetValueOrDefault("print_copies", "1"), out int pQty);
                    int totalQty = Math.Max(Math.Max(rawQty, pQty), 1);
                    orderQtyStr = totalQty.ToString("D4");
                }

                string custShort = data.TryGetValue("customer_short", out string? savedCustShort) && !string.IsNullOrWhiteSpace(savedCustShort)
                    ? savedCustShort
                    : _lookup.LookupCompanyShort(data.GetValueOrDefault("customer_name", ""));

                bool rowUseCln = data.TryGetValue("use_cln", out string? savedUseCln) && bool.TryParse(savedUseCln, out bool bCln)
                    ? bCln
                    : chkUseCln.Checked;
                string rowClnTxt = data.TryGetValue("cln_text", out string? savedClnTxt) && !string.IsNullOrEmpty(savedClnTxt)
                    ? savedClnTxt
                    : txtClnText.Text;

                var fields = new Dictionary<string, string>
                {
                    ["fd_num"] = fdMonth,
                    ["prod_order"] = data.GetValueOrDefault("prod_order", ""),
                    ["sales_order"] = data.GetValueOrDefault("sales_order", ""),
                    ["item_no"] = data.GetValueOrDefault("item_no", ""),
                    ["customer_short"] = custShort,
                    ["mat_no"] = data.GetValueOrDefault("mat_no", ""),
                    ["customer_po"] = data.GetValueOrDefault("customer_po", ""),
                    ["cust_mat_no"] = data.GetValueOrDefault("cust_mat_no", ""),
                    ["cust_job_no"] = data.GetValueOrDefault("cust_job_no", ""),
                    ["order_qty"] = orderQtyStr,
                    ["runner_blk_qty"] = data.GetValueOrDefault("runner_blk_qty", ""),
                    ["rail_length"] = data.GetValueOrDefault("rail_length", ""),
                    ["t1_length"] = data.GetValueOrDefault("t1_length", ""),
                    ["bs_size"] = data.GetValueOrDefault("bs_size", ""),
                    ["bs_length"] = data.GetValueOrDefault("bs_length", "")
                };

                var (zpl, err) = ZPLGenerator.GenerateFromTemplate(tmpl, _cfg.GetTemplateDir(), fields, copiesToPrint, rowUseCln, rowClnTxt);
                if (err != null || zpl == null)
                {
                    row.Cells["PrintState"].Value = "Parse Fail ❌";
                    failed++;
                    continue;
                }

                var (ok, _) = PrinterService.SendZpl(zebraPrinter, zpl);
                if (ok)
                {
                    PrintAnalyticsService.LogPrint(fields["prod_order"], tmpl, copiesToPrint);
                    row.Cells["PrintState"].Value = "Printed ✅";
                    row.Cells["SelectPrint"].Value = false;
                    printed++;
                }
                else
                {
                    row.Cells["PrintState"].Value = "Printer Err ❌";
                    failed++;
                }
            }

            ShowStatus($"🏁 Batch ZPL Print: {printed} Printed, {failed} Failed.", failed > 0);
        }

        private void PrintSelectedOrCurrentPdfDocs()
        {
            string docPrinter = cmbDocPrinter.Text.Trim();
            var checkedRows = dgvSavedPdfs.Rows.Cast<DataGridViewRow>()
                .Where(r => Convert.ToBoolean(r.Cells["SelectPrint"].Value ?? false))
                .ToList();

            if (!checkedRows.Any())
            {
                PrintPdfDocument();
                return;
            }

            int okCount = 0, failCount = 0;
            foreach (var row in checkedRows)
            {
                string path = row.Cells["FilePath"].Value?.ToString() ?? "";
                var (ok, _) = PrinterService.PrintPdfSilent(path, docPrinter);
                if (ok) okCount++;
                else failCount++;
            }
            ShowStatus($"🖨️ Printed {okCount} PDF document(s) ({failCount} failed).", failCount > 0);
        }


        private void StopPrinting()
        {
            var (ok, msg) = PrinterService.CancelJobs(cmbZebraPrinter.Text.Trim());
            if (ok) ShowStatus("✅ Sent cancel command (~JA) to printer buffer.");
            else ShowStatus($"❌ Cancel Error: {msg}", true);
        }

        private void PrintPdfDocument()
        {
            if (string.IsNullOrEmpty(_currentPdfPath)) { ShowStatus("❌ Please load a PDF file first.", true); return; }
            var (ok, msg) = PrinterService.PrintPdfSilent(_currentPdfPath, cmbDocPrinter.Text.Trim());
            if (ok) ShowStatus("✅ PDF printed 100% silently!");
            else ShowStatus($"❌ PDF Error: {msg}", true);
        }

        private void PreviewLabel()
        {
            if (_fieldSaveDebounceTimer != null && _fieldSaveDebounceTimer.Enabled)
            {
                _fieldSaveDebounceTimer.Stop();
                SaveCurrentFieldsToNetwork();
            }

            var (zpl, err) = BuildCurrentZpl();
            if (err != null || zpl == null) { MessageBox.Show(err, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

            try
            {
                Image img = PrinterService.RenderLabelaryPreview(zpl);
                var win = new Form { Text = "Visual Print Preview (Labelary)", Size = new Size(560, 420), StartPosition = FormStartPosition.CenterParent };
                var pb = new PictureBox { Image = img, Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.CenterImage };
                win.Controls.Add(pb);
                win.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Preview error: {ex.Message}", "Preview Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowStatus(string message, bool isError = false)
        {
            lblPrintStatus.Text = message;
            lblPrintStatus.ForeColor = isError ? Color.Red : Color.Green;
        }

        // =====================================================================
        // SETTINGS DIALOG
        // =====================================================================
        private void OpenSettingsWindow()
        {
            var win = new Form
            {
                Text = "Configuration & Settings",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(760, 0),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Segoe UI", 9.5f)
            };

            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(16),
                ColumnCount = 1,
                RowCount = 4
            };
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            mainLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 1. Override Default Excels
            mainLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 2. Extract Default Resources
            mainLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 3. Folder Directories Configuration
            mainLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 4. Centered Close Button

            // 1. Override Default Excels (Optional)
            var grpOverride = new GroupBox
            {
                Text = " Override Default Excels (Optional) ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 10, 12, 12),
                Margin = new Padding(0, 0, 0, 10)
            };

            var tblOverride = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 2
            };
            tblOverride.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tblOverride.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            tblOverride.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tblOverride.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tblOverride.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var btnOverrideMonth = new Button
            {
                Text = "Override Month FD",
                AutoSize = true,
                MinimumSize = new Size(215, 34),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 2, 12, 6)
            };
            string monthFileText = (_lookup.IsUsingCustomMonthFd && !string.IsNullOrEmpty(_cfg.Config.MonthFdPath))
                ? $"Custom: {Path.GetFileName(_cfg.Config.MonthFdPath)}"
                : "Using Embedded Default (Month FD.xlsx)";

            var lblOverrideMonth = new Label
            {
                Text = monthFileText,
                Font = new Font("Segoe UI", 9f, FontStyle.Italic),
                ForeColor = _lookup.IsUsingCustomMonthFd ? Color.DarkGreen : Color.DimGray,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 0, 12, 4)
            };

            var btnResetMonth = new Button
            {
                Text = "↺ Reset",
                AutoSize = true,
                MinimumSize = new Size(85, 32),
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 2, 0, 6)
            };

            btnOverrideMonth.Click += (s, e) =>
            {
                using var ofd = new OpenFileDialog { Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls" };
                if (ofd.ShowDialog() == DialogResult.OK && _lookup.LoadMonthFd(ofd.FileName))
                {
                    _cfg.Config.MonthFdPath = Path.GetFullPath(ofd.FileName);
                    _cfg.SaveConfig();
                    lblOverrideMonth.Text = $"Custom: {Path.GetFileName(ofd.FileName)}";
                    lblOverrideMonth.ForeColor = Color.DarkGreen;
                    UpdateFdDisplay();
                    MessageBox.Show("Custom Month FD Excel loaded and saved to settings.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };

            btnResetMonth.Click += (s, e) =>
            {
                _cfg.Config.MonthFdPath = "";
                _cfg.SaveConfig();
                _lookup.LoadEmbeddedMonthFd();
                lblOverrideMonth.Text = "Using Embedded Default (Month FD.xlsx)";
                lblOverrideMonth.ForeColor = Color.DimGray;
                UpdateFdDisplay();
            };

            var btnOverrideCompany = new Button
            {
                Text = "Override Company Formats",
                AutoSize = true,
                MinimumSize = new Size(215, 34),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 2, 12, 2)
            };
            string compFileText = (_lookup.IsUsingCustomCompany && !string.IsNullOrEmpty(_cfg.Config.CompanyPath))
                ? $"Custom: {Path.GetFileName(_cfg.Config.CompanyPath)}"
                : "Using Embedded Default (Company_Name_Short_Format.xlsx)";

            var lblOverrideCompany = new Label
            {
                Text = compFileText,
                Font = new Font("Segoe UI", 9f, FontStyle.Italic),
                ForeColor = _lookup.IsUsingCustomCompany ? Color.DarkGreen : Color.DimGray,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 0, 12, 0)
            };

            var btnResetCompany = new Button
            {
                Text = "↺ Reset",
                AutoSize = true,
                MinimumSize = new Size(85, 32),
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 2, 0, 2)
            };

            btnOverrideCompany.Click += (s, e) =>
            {
                using var ofd = new OpenFileDialog { Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls" };
                if (ofd.ShowDialog() == DialogResult.OK && _lookup.LoadCompanyShort(ofd.FileName))
                {
                    _cfg.Config.CompanyPath = Path.GetFullPath(ofd.FileName);
                    _cfg.SaveConfig();
                    lblOverrideCompany.Text = $"Custom: {Path.GetFileName(ofd.FileName)}";
                    lblOverrideCompany.ForeColor = Color.DarkGreen;
                    MessageBox.Show("Custom Company Formats Excel loaded and saved to settings.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };

            btnResetCompany.Click += (s, e) =>
            {
                _cfg.Config.CompanyPath = "";
                _cfg.SaveConfig();
                _lookup.LoadEmbeddedCompany();
                lblOverrideCompany.Text = "Using Embedded Default (Company_Name_Short_Format.xlsx)";
                lblOverrideCompany.ForeColor = Color.DimGray;
            };

            tblOverride.Controls.Add(btnOverrideMonth, 0, 0);
            tblOverride.Controls.Add(lblOverrideMonth, 1, 0);
            tblOverride.Controls.Add(btnResetMonth, 2, 0);
            tblOverride.Controls.Add(btnOverrideCompany, 0, 1);
            tblOverride.Controls.Add(lblOverrideCompany, 1, 1);
            tblOverride.Controls.Add(btnResetCompany, 2, 1);

            grpOverride.Controls.Add(tblOverride);
            mainLayout.Controls.Add(grpOverride, 0, 0);

            // 2. Extract Default Resources
            var grpExtract = new GroupBox
            {
                Text = " Extract Default Resources ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 10, 12, 12),
                Margin = new Padding(0, 0, 0, 10)
            };

            var flowExtract = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0)
            };

            var btnDlMonth = new Button
            {
                Text = "📥 Download Month FD.xlsx",
                AutoSize = true,
                MinimumSize = new Size(235, 34),
                Padding = new Padding(10, 0, 10, 0),
                Margin = new Padding(0, 0, 14, 0)
            };
            btnDlMonth.Click += (s, e) =>
            {
                using var sfd = new SaveFileDialog { Filter = "Excel (*.xlsx)|*.xlsx", FileName = "Month FD.xlsx", DefaultExt = ".xlsx" };
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    _lookup.GenerateDefaultMonthFd(sfd.FileName);
                    MessageBox.Show($"Month FD saved:\n{sfd.FileName}", "Saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };

            var btnDlCompany = new Button
            {
                Text = "📥 Download Company Names",
                AutoSize = true,
                MinimumSize = new Size(235, 34),
                Padding = new Padding(10, 0, 10, 0),
                Margin = new Padding(0)
            };
            btnDlCompany.Click += (s, e) =>
            {
                using var sfd = new SaveFileDialog { Filter = "Excel (*.xlsx)|*.xlsx", FileName = "Company_Name_Short_Format.xlsx", DefaultExt = ".xlsx" };
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    _lookup.GenerateDefaultCompany(sfd.FileName);
                    MessageBox.Show($"Company Names saved:\n{sfd.FileName}", "Saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };

            flowExtract.Controls.AddRange(new Control[] { btnDlMonth, btnDlCompany });
            grpExtract.Controls.Add(flowExtract);
            mainLayout.Controls.Add(grpExtract, 0, 1);

            // 3. Folder Directories Configuration
            var grpDirs = new GroupBox
            {
                Text = " Folder Directories Configuration ",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 10, 12, 12),
                Margin = new Padding(0, 0, 0, 12)
            };

            var tblDirs = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1
            };
            tblDirs.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tblDirs.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            tblDirs.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var btnTarget = new Button
            {
                Text = "📂 Outlook PDF Save Folder",
                AutoSize = true,
                MinimumSize = new Size(215, 34),
                Padding = new Padding(8, 0, 8, 0),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 2, 12, 2)
            };
            var lblTarget = new Label
            {
                Text = GetCleanTargetDir(),
                Font = new Font("Consolas", 8.8f),
                ForeColor = Color.Blue,
                AutoEllipsis = true,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };
            btnTarget.Click += (s, e) =>
            {
                using var fbd = new FolderBrowserDialog { SelectedPath = GetCleanTargetDir(), Description = "Select Folder for Saved OMS PDFs" };
                if (fbd.ShowDialog() == DialogResult.OK)
                {
                    _cfg.SetTargetDir(fbd.SelectedPath);
                    lblTarget.Text = GetCleanTargetDir();
                    if (lblOmsSaveDir != null) lblOmsSaveDir.Text = GetCleanTargetDir();
                }
            };

            tblDirs.Controls.Add(btnTarget, 0, 0);
            tblDirs.Controls.Add(lblTarget, 1, 0);

            grpDirs.Controls.Add(tblDirs);
            mainLayout.Controls.Add(grpDirs, 0, 2);

            // 4. Cleanly Centered Close Button with Proper Bottom Margin
            var btnClose = new Button
            {
                Text = "Close",
                Size = new Size(140, 36),
                Anchor = AnchorStyles.None,
                Margin = new Padding(0, 2, 0, 4)
            };
            btnClose.Click += (s, e) => win.Close();
            mainLayout.Controls.Add(btnClose, 0, 3);

            win.CancelButton = btnClose;
            win.Controls.Add(mainLayout);
            win.ShowDialog(this);
        }

        private void BuildAnalyticsTab(Control parent)
        {
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(4) };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            // Row 0: Interactive Filter & Action Toolbar
            var topBar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0, 0, 0, 8) };

            _cmbAnalyticsRange = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 125, Margin = new Padding(0, 5, 6, 0) };
            _cmbAnalyticsRange.Items.AddRange(new object[] { "Last 14 Days", "Last 30 Days", "This Month", "Last Month", "All Time", "Custom" });
            _cmbAnalyticsRange.SelectedIndex = 0;
            _cmbAnalyticsRange.SelectedIndexChanged += (s, e) => ApplyAnalyticsRangePreset();

            _dtAnalyticsFrom = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MMM/yy", Width = 115, Margin = new Padding(0, 5, 4, 0), Value = DateTime.Today.AddDays(-13) };
            _dtAnalyticsTo = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MMM/yy", Width = 115, Margin = new Padding(0, 5, 8, 0), Value = DateTime.Today };
            _dtAnalyticsFrom.ValueChanged += (s, e) => OnCustomDateChanged();
            _dtAnalyticsTo.ValueChanged += (s, e) => OnCustomDateChanged();

            _cmbAnalyticsGroup = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90, Margin = new Padding(0, 5, 6, 0) };
            _cmbAnalyticsGroup.Items.AddRange(new object[] { "Daily", "Monthly" });
            _cmbAnalyticsGroup.SelectedIndex = 0;
            _cmbAnalyticsGroup.SelectedIndexChanged += (s, e) => ApplyAnalyticsFilters();

            _cmbAnalyticsTemplate = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 145, Margin = new Padding(0, 5, 8, 0) };
            _cmbAnalyticsTemplate.Items.Add("All Templates");
            _cmbAnalyticsTemplate.SelectedIndex = 0;
            _cmbAnalyticsTemplate.SelectedIndexChanged += (s, e) => ApplyAnalyticsFilters();

            var btnRefresh = new Button { Text = "🔄 Refresh", AutoSize = true, MinimumSize = new Size(95, 30), BackColor = Color.FromArgb(13, 110, 253), ForeColor = Color.White, Font = new Font("Segoe UI", 9f, FontStyle.Bold), FlatStyle = FlatStyle.Flat, Margin = new Padding(0, 2, 6, 0) };
            btnRefresh.FlatAppearance.BorderSize = 0;
            btnRefresh.Click += (s, e) =>
            {
                _isUpdatingAnalyticsFilters = true;
                _cmbAnalyticsTemplate.SelectedIndex = 0;
                _txtAnalyticsSearch.Text = "";
                _selectedBarBucket = null;
                _selectedPrintType = null;
                _isUpdatingAnalyticsFilters = false;
                RefreshAnalyticsTab();
            };

            var btnExportCsv = new Button { Text = "📥 Export CSV", AutoSize = true, MinimumSize = new Size(110, 30), Margin = new Padding(0, 2, 6, 0) };
            btnExportCsv.Click += (s, e) => ExportAnalyticsCsv();

            var btnOpenDir = new Button { Text = "📂 Folder", AutoSize = true, MinimumSize = new Size(85, 30), Margin = new Padding(0, 2, 10, 0) };
            btnOpenDir.Click += (s, e) => { try { Directory.CreateDirectory(PrintAnalyticsService.DefaultAnalyticsDir); Process.Start(new ProcessStartInfo(PrintAnalyticsService.DefaultAnalyticsDir) { UseShellExecute = true }); } catch { } };

            var lblTrackingSince = new Label { Text = "📅 Since: 02-Dec-2026", AutoSize = true, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = Color.DimGray, Margin = new Padding(4, 9, 0, 0) };

            topBar.Controls.AddRange(new Control[]
            {
                _cmbAnalyticsRange, _dtAnalyticsFrom, new Label { Text = "to", AutoSize = true, Margin = new Padding(0, 8, 4, 0) }, _dtAnalyticsTo,
                _cmbAnalyticsGroup, _cmbAnalyticsTemplate, btnRefresh, btnExportCsv, btnOpenDir, lblTrackingSince
            });

            // Row 1: KPI Cards
            var kpiGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 4, RowCount = 1, Margin = new Padding(0, 0, 0, 8) };
            for (int i = 0; i < 4; i++) kpiGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25f));

            _lblStatUniqueAll = AddKpiCard(kpiGrid, 0, "Unique Orders (Selected)", "0", Color.FromArgb(15, 81, 50));
            _lblStatHoursSaved = AddKpiCard(kpiGrid, 1, "Hours Saved (70s / Order)", "0.0 hrs", Color.FromArgb(25, 135, 84));
            _lblStatTotalPrints = AddKpiCard(kpiGrid, 2, "Total Print Events", "0", Color.FromArgb(10, 88, 202));
            _lblStatReprints = AddKpiCard(kpiGrid, 3, "Reprints (Excluded)", "0", Color.FromArgb(180, 100, 0));

            // Row 2: Split 4-Chart Dashboard (Top) + Searchable History Table (Bottom)
            var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal, SplitterDistance = 380 };

            var grpChart = new GroupBox { Text = " 📊 Interactive Analytics Charts (Click any bar/slice to filter all charts • Click again or empty space to show all) ", Dock = DockStyle.Fill, Padding = new Padding(8) };
            split.Panel1.Controls.Add(grpChart);

            var grpHistory = new GroupBox { Text = " 🗂️ Print History ", Dock = DockStyle.Fill, Padding = new Padding(8) };
            var histLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
            histLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            histLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            var histBar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, Margin = new Padding(0, 0, 0, 4) };
            histBar.Controls.Add(new Label { Text = "🔍 Search Order / PC:", AutoSize = true, Font = new Font("Segoe UI", 9f, FontStyle.Bold), Margin = new Padding(0, 6, 6, 0) });

            _txtAnalyticsSearch = new TextBox { Width = 200, PlaceholderText = "Type Order No or PC...", Margin = new Padding(0, 3, 12, 0) };
            _txtAnalyticsSearch.TextChanged += (s, e) => ApplyAnalyticsFilters();

            _lblActiveBarFilter = new Label { Text = "", AutoSize = true, ForeColor = Color.FromArgb(10, 88, 202), Font = new Font("Segoe UI", 9f, FontStyle.Bold), Margin = new Padding(0, 6, 6, 0) };
            _btnClearBarFilter = new Button { Text = "✕ Clear Chart Filters", AutoSize = true, Visible = false, Margin = new Padding(0, 2, 0, 0) };
            _btnClearBarFilter.Click += (s, e) =>
            {
                _isUpdatingAnalyticsFilters = true;
                _selectedBarBucket = null;
                _selectedPrintType = null;
                _txtAnalyticsSearch.Text = "";
                _cmbAnalyticsTemplate.SelectedIndex = 0;
                _isUpdatingAnalyticsFilters = false;
                ApplyAnalyticsFilters();
            };

            histBar.Controls.AddRange(new Control[] { _txtAnalyticsSearch, _lblActiveBarFilter, _btnClearBarFilter });

            _dgvAnalyticsHistory = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
            _dgvAnalyticsHistory.Columns.Add("Timestamp", "Date & Time");
            _dgvAnalyticsHistory.Columns.Add("ProdOrder", "Prod Order");
            _dgvAnalyticsHistory.Columns.Add("Template", "Template");
            _dgvAnalyticsHistory.Columns.Add("Copies", "Copies");
            _dgvAnalyticsHistory.Columns.Add("Machine", "PC Name");
            _dgvAnalyticsHistory.Columns.Add("Type", "Type");

            histLayout.Controls.Add(histBar, 0, 0);
            histLayout.Controls.Add(_dgvAnalyticsHistory, 0, 1);
            grpHistory.Controls.Add(histLayout);
            split.Panel2.Controls.Add(grpHistory);

            // Wire all 4 interactive charts ONCE (cross-filters all 4 charts, KPIs, and Print History)
            AttachAnalyticsCharts(
                grpChart,
                _cmbAnalyticsTemplate,
                _txtAnalyticsSearch,
                bucket =>
                {
                    if (bucket == null || (_selectedBarBucket != null && _selectedBarBucket.Label == bucket.Label))
                        _selectedBarBucket = null;
                    else
                        _selectedBarBucket = bucket;
                    ApplyAnalyticsFilters();
                },
                printType =>
                {
                    if (string.IsNullOrEmpty(printType) || string.Equals(_selectedPrintType, printType, StringComparison.OrdinalIgnoreCase))
                        _selectedPrintType = null;
                    else
                        _selectedPrintType = printType;
                    ApplyAnalyticsFilters();
                });

            layout.Controls.Add(topBar, 0, 0);
            layout.Controls.Add(kpiGrid, 0, 1);
            layout.Controls.Add(split, 0, 2);
            parent.Controls.Add(layout);
        }
        private Label AddKpiCard(TableLayoutPanel grid, int col, string title, string value, Color accent)
        {
            var card = new Panel { Dock = DockStyle.Fill, Height = 74, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle, Padding = new Padding(10, 6, 10, 6), Margin = new Padding(4) };
            var lblVal = new Label { Text = value, Dock = DockStyle.Fill, Font = new Font("Segoe UI", 13f, FontStyle.Bold), ForeColor = accent, TextAlign = ContentAlignment.MiddleLeft };
            var lblTitle = new Label { Text = title, Dock = DockStyle.Top, Height = 20, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = Color.DimGray };
            card.Controls.Add(lblVal);
            card.Controls.Add(lblTitle);
            grid.Controls.Add(card, col, 0);
            return lblVal;
        }

        private void RefreshAnalyticsTab()
        {
            _allAnalyticsEntries = PrintAnalyticsService.LoadAll();
            _selectedBarBucket = null;

            string prevTmpl = _cmbAnalyticsTemplate.Text;
            _isUpdatingAnalyticsFilters = true;
            _cmbAnalyticsTemplate.Items.Clear();
            _cmbAnalyticsTemplate.Items.Add("All Templates");
            foreach (string t in _allAnalyticsEntries.Select(x => x.Template).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(x => x))
                _cmbAnalyticsTemplate.Items.Add(t);
            int idx = _cmbAnalyticsTemplate.Items.IndexOf(prevTmpl);
            _cmbAnalyticsTemplate.SelectedIndex = idx >= 0 ? idx : 0;
            _isUpdatingAnalyticsFilters = false;

            ApplyAnalyticsRangePreset();
        }

        private void ApplyAnalyticsRangePreset()
        {
            if (_isUpdatingAnalyticsFilters) return;
            _isUpdatingAnalyticsFilters = true;
            DateTime today = DateTime.Today;
            switch (_cmbAnalyticsRange.Text)
            {
                case "Last 14 Days":
                    _dtAnalyticsFrom.Value = today.AddDays(-13);
                    _dtAnalyticsTo.Value = today;
                    _cmbAnalyticsGroup.SelectedItem = "Daily";
                    break;
                case "Last 30 Days":
                    _dtAnalyticsFrom.Value = today.AddDays(-29);
                    _dtAnalyticsTo.Value = today;
                    _cmbAnalyticsGroup.SelectedItem = "Daily";
                    break;
                case "This Month":
                    _dtAnalyticsFrom.Value = new DateTime(today.Year, today.Month, 1);
                    _dtAnalyticsTo.Value = today;
                    _cmbAnalyticsGroup.SelectedItem = "Daily";
                    break;
                case "Last Month":
                    var firstLast = new DateTime(today.Year, today.Month, 1).AddMonths(-1);
                    _dtAnalyticsFrom.Value = firstLast;
                    _dtAnalyticsTo.Value = firstLast.AddMonths(1).AddDays(-1);
                    _cmbAnalyticsGroup.SelectedItem = "Daily";
                    break;
                case "All Time":
                    _dtAnalyticsFrom.Value = _allAnalyticsEntries.Any() ? _allAnalyticsEntries.Min(x => x.Timestamp).Date : today;
                    _dtAnalyticsTo.Value = today;
                    _cmbAnalyticsGroup.SelectedItem = "Monthly";
                    break;
            }
            _isUpdatingAnalyticsFilters = false;
            ApplyAnalyticsFilters();
        }

        private void OnCustomDateChanged()
        {
            if (_isUpdatingAnalyticsFilters) return;
            _isUpdatingAnalyticsFilters = true;
            _cmbAnalyticsRange.SelectedItem = "Custom";
            _isUpdatingAnalyticsFilters = false;
            ApplyAnalyticsFilters();
        }

        private void ApplyAnalyticsFilters()
        {
            if (_isUpdatingAnalyticsFilters) return;

            DateTime? from = _cmbAnalyticsRange.Text == "All Time" ? null : _dtAnalyticsFrom.Value.Date;
            DateTime? to = _cmbAnalyticsRange.Text == "All Time" ? null : _dtAnalyticsTo.Value.Date;
            bool byMonth = _cmbAnalyticsGroup.Text == "Monthly";
            string search = (_txtAnalyticsSearch?.Text ?? "").Trim();

            var dash = PrintAnalyticsService.BuildDashboard(
                _allAnalyticsEntries,
                from,
                to,
                _cmbAnalyticsTemplate.Text,
                byMonth,
                _selectedBarBucket?.PeriodStart,
                _selectedBarBucket?.PeriodEnd,
                _selectedPrintType,
                search);

            _lblStatUniqueAll.Text = dash.UniqueOrders.ToString("N0");
            _lblStatHoursSaved.Text = $"{dash.HoursSaved:F1} hrs ({dash.HoursSaved * 60.0:F1} min)";
            _lblStatTotalPrints.Text = dash.TotalPrintEvents.ToString("N0");
            _lblStatReprints.Text = dash.ReprintCount.ToString("N0");

            _analyticsBuckets = dash.Buckets;
            _currentAnalyticsRows = dash.HistoryRows;

            UpdateAnalyticsCharts(dash);
            BindAnalyticsHistoryGrid();
        }

        private void BindAnalyticsHistoryGrid()
        {
            string q = (_txtAnalyticsSearch?.Text ?? "").Trim();
            var activeTags = new List<string>();

            if (_cmbAnalyticsTemplate != null && _cmbAnalyticsTemplate.SelectedIndex > 0)
                activeTags.Add($"Template: {_cmbAnalyticsTemplate.Text}");
            if (_selectedBarBucket != null)
                activeTags.Add($"Date: {_selectedBarBucket.Label}");
            if (!string.IsNullOrEmpty(_selectedPrintType))
                activeTags.Add($"Type: {_selectedPrintType}");
            if (!string.IsNullOrEmpty(q))
                activeTags.Add($"Search: {q}");

            if (activeTags.Count > 0)
            {
                _lblActiveBarFilter.Text = "Filtered by " + string.Join(" | ", activeTags);
                _btnClearBarFilter.Visible = true;
            }
            else
            {
                _lblActiveBarFilter.Text = "";
                _btnClearBarFilter.Visible = false;
            }

            _dgvAnalyticsHistory.SuspendLayout();
            _dgvAnalyticsHistory.Rows.Clear();
            foreach (var r in _currentAnalyticsRows.Take(1000))
            {
                _dgvAnalyticsHistory.Rows.Add(
                    r.Entry.Timestamp.ToString("dd-MM-yyyy HH:mm:ss"),
                    r.Entry.ProdOrder,
                    r.Entry.Template,
                    r.Entry.Copies,
                    r.Entry.Machine,
                    r.IsUniqueFirstPrint ? "✅ Unique" : "🔁 Reprint");
            }
            _dgvAnalyticsHistory.ResumeLayout();
        }

        #region Analytics Charts Integration

        private readonly AnalyticsChartsPanel _analyticsCharts = new() { Dock = DockStyle.Fill };
        private string? _selectedPrintType = null;
        private bool _chartsEventsAttached = false;

        private void AttachAnalyticsCharts(
            Control chartHostContainer,
            ComboBox? templateComboBox = null,
            TextBox? searchTextBox = null,
            Action<AnalyticsChartBucket?>? onBucketClicked = null,
            Action<string>? onPrintTypeClicked = null)
        {
            chartHostContainer.Controls.Clear();
            chartHostContainer.Controls.Add(_analyticsCharts);

            if (_chartsEventsAttached) return;
            _chartsEventsAttached = true;

            _analyticsCharts.TemplateSliceClicked += tmpl =>
            {
                if (templateComboBox == null) return;
                // Click same slice again or empty space -> reset to "All Templates"
                if (string.IsNullOrEmpty(tmpl) || string.Equals(templateComboBox.Text, tmpl, StringComparison.OrdinalIgnoreCase))
                    templateComboBox.SelectedIndex = 0;
                else if (templateComboBox.Items.Contains(tmpl))
                    templateComboBox.SelectedItem = tmpl;
            };

            _analyticsCharts.MachineBarClicked += pcName =>
            {
                if (searchTextBox == null) return;
                // Click same PC bar again or empty space -> clear search box
                if (string.IsNullOrEmpty(pcName) || string.Equals(searchTextBox.Text.Trim(), pcName, StringComparison.OrdinalIgnoreCase))
                    searchTextBox.Text = "";
                else
                    searchTextBox.Text = pcName;
            };

            _analyticsCharts.BucketClicked += bucket => onBucketClicked?.Invoke(bucket);
            _analyticsCharts.PrintTypeSliceClicked += type => onPrintTypeClicked?.Invoke(type);
        }

        private void UpdateAnalyticsCharts(AnalyticsDashboardData data)
        {
            _analyticsCharts.SetData(data);
        }

        #endregion
        private void ExportAnalyticsCsv()
        {
            using var sfd = new SaveFileDialog { Filter = "CSV Files (*.csv)|*.csv", FileName = $"LabelPrintAnalytics_{DateTime.Now:yyyyMMdd}.csv" };
            if (sfd.ShowDialog() != DialogResult.OK) return;
            PrintAnalyticsService.ExportCsv(sfd.FileName, _currentAnalyticsRows);
            MessageBox.Show($"Exported {_currentAnalyticsRows.Count} rows to:\n{sfd.FileName}", "Export Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void OnAnalyticsChartMouseMove(object? sender, MouseEventArgs e)
        {
            int hit = -1;
            for (int i = 0; i < _analyticsBarRects.Count; i++)
            {
                if (_analyticsBarRects[i].Contains(e.Location)) { hit = i; break; }
            }
            if (hit != _hoveredBarIndex)
            {
                _hoveredBarIndex = hit;
                _pnlAnalyticsChart.Invalidate();
                if (hit >= 0 && hit < _analyticsBuckets.Count)
                {
                    var b = _analyticsBuckets[hit];
                    _analyticsTip.Show($"{b.Label}: {b.UniqueCount} unique order(s) • {b.HoursSaved:F2} hrs ({b.HoursSaved * 60.0:F1} min) saved (click to filter)", _pnlAnalyticsChart, e.X + 12, e.Y - 24);
                }
                else
                {
                    _analyticsTip.Hide(_pnlAnalyticsChart);
                }
            }
        }

        private void OnAnalyticsChartMouseClick(object? sender, MouseEventArgs e)
        {
            for (int i = 0; i < _analyticsBarRects.Count; i++)
            {
                if (_analyticsBarRects[i].Contains(e.Location) && i < _analyticsBuckets.Count)
                {
                    var clicked = _analyticsBuckets[i];
                    _selectedBarBucket = (_selectedBarBucket == clicked) ? null : clicked;
                    _pnlAnalyticsChart.Invalidate();
                    BindAnalyticsHistoryGrid();
                    return;
                }
            }
        }

        private void DrawAnalyticsChart(object? sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            _analyticsBarRects.Clear();

            int w = _pnlAnalyticsChart.Width, h = _pnlAnalyticsChart.Height;
            if (_analyticsBuckets.Count == 0)
            {
                using var f = new Font("Segoe UI", 10f, FontStyle.Italic);
                g.DrawString("No print logs in this date range.", f, Brushes.Gray, 20, 20);
                return;
            }

            int padLeft = 36, padRight = 16, padTop = 26, padBottom = 34;
            int plotW = Math.Max(w - padLeft - padRight, 50);
            int plotH = Math.Max(h - padTop - padBottom, 40);
            int maxVal = Math.Max(_analyticsBuckets.Max(x => x.UniqueCount), 1);

            int n = _analyticsBuckets.Count;
            int slotW = Math.Max(plotW / n, 12);
            int barW = Math.Clamp(slotW - 10, 10, 48);

            using var normalBrush = new SolidBrush(Color.FromArgb(25, 135, 84));
            using var hoverBrush = new SolidBrush(Color.FromArgb(13, 110, 253));
            using var selectedBrush = new SolidBrush(Color.FromArgb(217, 119, 6));
            using var valFont = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            using var axisFont = new Font("Segoe UI", 7.8f);

            int labelStep = n > 16 ? (int)Math.Ceiling(n / 14.0) : 1;

            for (int i = 0; i < n; i++)
            {
                var b = _analyticsBuckets[i];
                int barH = Math.Max((int)((double)b.UniqueCount / maxVal * plotH), 4);
                int x = padLeft + i * slotW + (slotW - barW) / 2;
                int y = padTop + (plotH - barH);

                var rect = new Rectangle(x, y, barW, barH);
                _analyticsBarRects.Add(rect);

                Brush brush = (_selectedBarBucket == b) ? selectedBrush : (i == _hoveredBarIndex ? hoverBrush : normalBrush);
                g.FillRectangle(brush, rect);

                g.DrawString(b.UniqueCount.ToString(), valFont, Brushes.Black, x + (barW / 2) - 8, y - 16);
                if (i % labelStep == 0 || i == n - 1)
                    g.DrawString(b.Label, axisFont, Brushes.DimGray, x - 2, padTop + plotH + 6);
            }
        }

    }
}
