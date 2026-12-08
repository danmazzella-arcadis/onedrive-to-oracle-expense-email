using System.ComponentModel;
using System.Drawing.Imaging;
using System.IO;

namespace ExpenseReceiptSender;

internal static class Program
{
    [STAThread]
    static void Main()
    {
        using var mutex = new Mutex(false, "Local\\ARCADIS-Expense-Receipt-Automation-GUI");
        if (!mutex.WaitOne(0))
        {
            MessageBox.Show("Expense Receipt Sender is already running.", "Expense Receipt Sender", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
    }
}

public sealed class MainForm : Form
{
    private readonly AppConfiguration _configuration;
    private readonly System.Windows.Forms.Timer _scanTimer;
    private readonly System.Windows.Forms.Timer _countdownTimer;
    private readonly System.Windows.Forms.Timer _settleTimer;
    private readonly NotifyIcon _trayIcon;
    private readonly ContextMenuStrip _trayMenu;
    private FileSystemWatcher? _sourceWatcher;
    private readonly HashSet<string> _observedFiles = new(StringComparer.OrdinalIgnoreCase);

    private readonly ToolStripMenuItem _pauseMenuItem;
    private readonly TextBox _sourceText = new();
    private readonly TextBox _sentText = new();
    private readonly TextBox _logText = new();
    private readonly TextBox _senderText = new();
    private readonly TextBox _recipientText = new();
    private readonly NumericUpDown _interval = new();
    private readonly CheckBox _startMinimized = new();
    private readonly CheckBox _monitor = new() { Text = "Monitor folder automatically", Checked = true, AutoSize = true };
    private readonly Label _status = new();
    private readonly Label _lastScan = new();
    private readonly Label _pendingCount = new();
    private readonly Label _nextScan = new();
    private readonly RichTextBox _activity = new();
    private readonly ListView _pendingFiles = new();
    private readonly Label _headerStatus = new();
    private readonly Button _sendNow = new();
    private readonly Button _save = new();
    private readonly Button _minimizeToTray = new();
    private DateTime _nextScanAt;
    private bool _allowClose;
    private bool _scanInProgress;

    public MainForm()
    {
        _configuration = AppConfiguration.Load();
        Text = "Expense Receipt Sender";
        AllowDrop = true;

        ClientSize = new Size(980, 680);
        MinimumSize = new Size(860, 620);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.FromArgb(246, 248, 252);
        Font = new Font("Segoe UI", 9F);
        Icon = LoadApplicationIcon();

        _scanTimer = new System.Windows.Forms.Timer { Interval = _configuration.ScanIntervalSeconds * 1000 };
        _scanTimer.Tick += async (_, _) =>
        {
            if (_monitor.Checked) await RunScanAsync();
        };

        _countdownTimer = new System.Windows.Forms.Timer { Interval = 1000 };
        _countdownTimer.Tick += (_, _) => UpdateCountdown();

        _settleTimer = new System.Windows.Forms.Timer { Interval = 1000 };
        _settleTimer.Tick += async (_, _) => await SettlePendingFilesAsync();

        _trayMenu = new ContextMenuStrip();
        _trayMenu.Items.Add("Show configuration", null, (_, _) => RestoreWindow());
        _trayMenu.Items.Add("Send pending files now", null, async (_, _) => await RunScanAsync());
        _pauseMenuItem = new ToolStripMenuItem("Pause monitoring", null, (_, _) => ToggleMonitoringFromTray());
        _trayMenu.Items.Add(_pauseMenuItem);
        _trayMenu.Items.Add(new ToolStripSeparator());
        _trayMenu.Items.Add("Exit", null, (_, _) => ExitApplication());

        _trayIcon = new NotifyIcon
        {
            Text = "Expense Receipt Sender",
            Icon = LoadApplicationIcon(),
            ContextMenuStrip = _trayMenu,
            Visible = true
        };
        _trayIcon.DoubleClick += (_, _) => RestoreWindow();

        BuildInterface();
        DragEnter += MainForm_DragEnter;
        DragDrop += MainForm_DragDrop;
        Resize += (_, _) =>
        {
            if (WindowState == FormWindowState.Minimized) HideToTray(showNotification: false);
        };

        FormClosing += (_, e) =>
        {
            if (!_allowClose)
            {
                e.Cancel = true;
                HideToTray(showNotification: false);
            }
        };

        WindowState = FormWindowState.Normal;
        Show();

        if (_configuration.StartMinimized)
        {
            HideToTray(showNotification: false);
        }

        _countdownTimer.Start();
        _scanTimer.Start();
        StartSourceWatcher();
        UpdatePendingCount();
        UpdateCountdown();
    }

    private void BuildInterface()
    {
        var header = new Panel { Dock = DockStyle.Top, Height = 104, BackColor = Color.FromArgb(32, 52, 86) };
        var brand = new Panel
        {
            Location = new Point(24, 22),
            Size = new Size(52, 52),
            BackColor = Color.FromArgb(48, 109, 190)
        };
        var brandMark = new Label
        {
            Text = "ER",
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = Color.White,
            Font = new Font("Segoe UI Semibold", 14F)
        };
        brand.Controls.Add(brandMark);

        var title = new Label { Text = "Expense Receipt Sender", Font = new Font("Segoe UI Semibold", 18F), ForeColor = Color.White, Location = new Point(88, 20), AutoSize = true };
        var subtitle = new Label { Text = "OneDrive → Outlook → Oracle", Font = new Font("Segoe UI", 9F), ForeColor = Color.FromArgb(190, 205, 228), Location = new Point(90, 57), AutoSize = true };

        _headerStatus.Text = "Monitoring active";
        _headerStatus.Font = new Font("Segoe UI Semibold", 9F);
        _headerStatus.ForeColor = Color.FromArgb(207, 243, 219);
        _headerStatus.BackColor = Color.FromArgb(57, 95, 74);
        _headerStatus.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        _headerStatus.Width = 150;
        _headerStatus.Height = 34;
        _headerStatus.TextAlign = ContentAlignment.MiddleCenter;
        _headerStatus.Location = new Point(header.Width - _headerStatus.Width - 24, 35);

        header.Resize += (_, _) => _headerStatus.Location = new Point(header.Width - _headerStatus.Width - 24, 35);
        header.Controls.Add(brand);
        header.Controls.Add(title);
        header.Controls.Add(subtitle);
        header.Controls.Add(_headerStatus);

        var content = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            Padding = new Padding(22),
            BackColor = BackColor
        };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58));
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42));

        var left = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 0, 12, 0) };
        left.Controls.Add(CreateConfigurationPanel());

        var right = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12, 0, 0, 0) };
        right.Controls.Add(CreateActivityPanel());

        content.Controls.Add(left, 0, 0);
        content.Controls.Add(right, 1, 0);

        Controls.Add(content);
        Controls.Add(header);

        LoadConfiguration();
    }

    private GroupBox CreateConfigurationPanel()
    {
        var box = new GroupBox
        {
            Text = "  CONFIGURATION  ",
            Dock = DockStyle.Fill,
            Padding = new Padding(18, 10, 18, 16)
        };

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 10, ColumnCount = 2 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 118));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (var row = 0; row < 8; row++)
        {
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
        }
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        layout.Controls.Add(CreateLabel("Source folder"), 0, 0);
        layout.Controls.Add(CreateFieldRow(_sourceText, () => OpenFolder(_sourceText.Text, "incoming folder")), 1, 0);
        layout.Controls.Add(CreateLabel("Sent folder"), 0, 1);
        layout.Controls.Add(CreateFieldRow(_sentText, () => OpenFolder(_sentText.Text, "sent folder")), 1, 1);
        layout.Controls.Add(CreateLabel("Log file"), 0, 2);
        layout.Controls.Add(CreateFieldRow(_logText, OpenLogLocation), 1, 2);
        layout.Controls.Add(CreateLabel("Sender"), 0, 3);
        layout.Controls.Add(CreateFieldRow(_senderText), 1, 3);
        layout.Controls.Add(CreateLabel("Recipient"), 0, 4);
        layout.Controls.Add(CreateFieldRow(_recipientText), 1, 4);
        layout.Controls.Add(CreateLabel("Scan interval"), 0, 5);

        _interval.Minimum = 1;
        _interval.Maximum = 1440;
        _interval.Value = 60;
        _interval.Enabled = true;
        _interval.Width = 90;
        _interval.DecimalPlaces = 0;
        var intervalRow = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(0, 4, 0, 0) };
        intervalRow.Controls.Add(_interval);
        intervalRow.Controls.Add(new Label { Text = "minutes", AutoSize = true, Margin = new Padding(6, 6, 0, 0) });
        layout.Controls.Add(intervalRow, 1, 5);

        _monitor.Dock = DockStyle.Fill;
        _monitor.TextAlign = ContentAlignment.MiddleLeft;
        _monitor.Margin = new Padding(0, 6, 0, 0);
        _startMinimized.Dock = DockStyle.Fill;
        _startMinimized.TextAlign = ContentAlignment.MiddleLeft;
        _startMinimized.Margin = new Padding(0, 6, 0, 0);
        layout.Controls.Add(_monitor, 1, 6);
        layout.Controls.Add(_startMinimized, 1, 7);

        _sendNow.Text = "Send Pending Now";
        _sendNow.BackColor = Color.FromArgb(42, 74, 118);
        _sendNow.ForeColor = Color.White;
        _sendNow.FlatStyle = FlatStyle.Flat;
        _sendNow.Height = 38;
        _sendNow.Width = 150;
        _sendNow.Click += async (_, _) => await RunScanAsync();

        _save.Text = "Save Settings";
        _save.BackColor = Color.FromArgb(70, 122, 92);
        _save.ForeColor = Color.White;
        _save.FlatStyle = FlatStyle.Flat;
        _save.Height = 38;
        _save.Width = 130;
        _save.Click += (_, _) => SaveConfiguration();

        _minimizeToTray.Text = "Minimize to Tray";
        _minimizeToTray.BackColor = Color.FromArgb(238, 242, 247);
        _minimizeToTray.ForeColor = Color.FromArgb(42, 74, 118);
        _minimizeToTray.FlatStyle = FlatStyle.Flat;
        _minimizeToTray.Height = 38;
        _minimizeToTray.Width = 150;
        _minimizeToTray.Click += (_, _) => HideToTray();

        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(0, 8, 0, 0) };
        actions.Controls.Add(_sendNow);
        actions.Controls.Add(_save);
        actions.Controls.Add(_minimizeToTray);
        layout.Controls.Add(actions, 1, 8);

        box.Controls.Add(layout);
        return box;
    }

    private GroupBox CreateActivityPanel()
    {
        var box = new GroupBox
        {
            Text = "  ACTIVITY  ",
            Dock = DockStyle.Fill,
            Padding = new Padding(12, 10, 12, 12)
        };

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 4 };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 112));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 150));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var statusCard = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.FromArgb(228, 238, 230),
            Padding = new Padding(16, 10, 16, 10)
        };

        _status.Dock = DockStyle.Top;
        _status.Height = 34;
        _status.Font = new Font("Segoe UI Semibold", 11F);
        _status.ForeColor = Color.FromArgb(45, 115, 70);
        _status.TextAlign = ContentAlignment.MiddleLeft;

        _pendingCount.Dock = DockStyle.Left;
        _pendingCount.Width = 150;
        _pendingCount.Font = new Font("Segoe UI Semibold", 18F);
        _pendingCount.ForeColor = Color.FromArgb(42, 74, 118);
        _pendingCount.TextAlign = ContentAlignment.MiddleLeft;

        _nextScan.Dock = DockStyle.Right;
        _nextScan.Width = 150;
        _nextScan.Font = new Font("Segoe UI", 9F);
        _nextScan.ForeColor = Color.FromArgb(91, 103, 116);
        _nextScan.TextAlign = ContentAlignment.MiddleRight;

        statusCard.Controls.Add(_pendingCount);
        statusCard.Controls.Add(_nextScan);
        statusCard.Controls.Add(_status);

        _lastScan.Text = "Last scan: waiting";
        _lastScan.ForeColor = Color.FromArgb(91, 103, 116);
        _lastScan.Dock = DockStyle.Fill;
        _lastScan.TextAlign = ContentAlignment.MiddleLeft;

        _activity.ReadOnly = true;
        _activity.BorderStyle = BorderStyle.None;
        _activity.BackColor = Color.White;
        _activity.Dock = DockStyle.Fill;
        _activity.Font = new Font("Consolas", 8.5F);
        _activity.AppendText("Ready. Automated activity will appear here.");

        _pendingFiles.Dock = DockStyle.Fill;
        _pendingFiles.BorderStyle = BorderStyle.None;
        _pendingFiles.View = View.Details;
        _pendingFiles.FullRowSelect = true;
        _pendingFiles.HeaderStyle = ColumnHeaderStyle.None;
        _pendingFiles.BackColor = Color.White;
        _pendingFiles.Columns.Add("Receipt", 220);
        _pendingFiles.Columns.Add("Size", 80);
        _pendingFiles.Columns.Add("Modified", 110);

        var queueContainer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            RowCount = 2,
            BackColor = Color.White,
            Padding = new Padding(10)
        };
        queueContainer.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
        queueContainer.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        queueContainer.Controls.Add(new Label
        {
            Text = "PENDING RECEIPTS",
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI Semibold", 8.5F),
            ForeColor = Color.FromArgb(91, 103, 116),
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);
        queueContainer.Controls.Add(_pendingFiles, 0, 1);

        var activityContainer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            RowCount = 2,
            BackColor = Color.White,
            Padding = new Padding(10)
        };
        activityContainer.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
        activityContainer.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var activityHeader = new Label
        {
            Text = "RECENT ACTIVITY",
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI Semibold", 8.5F),
            ForeColor = Color.FromArgb(91, 103, 116),
            TextAlign = ContentAlignment.MiddleLeft
        };

        activityContainer.Controls.Add(activityHeader, 0, 0);
        activityContainer.Controls.Add(_activity, 0, 1);
        layout.Controls.Add(statusCard, 0, 0);
        layout.Controls.Add(_lastScan, 0, 1);
        layout.Controls.Add(queueContainer, 0, 2);
        layout.Controls.Add(activityContainer, 0, 3);
        box.Controls.Add(layout);
        return box;
    }

    private static Label CreateLabel(string text) => new() { Text = text, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };

    private static Panel CreateFieldRow(TextBox textBox, Action? iconAction = null)
    {
        textBox.Dock = DockStyle.Fill;
        textBox.Margin = new Padding(0);

        var panel = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(0, 4, 0, 4)
        };

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = iconAction is null ? 1 : 2,
            RowCount = 1,
            Margin = new Padding(0)
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        if (iconAction is not null)
        {
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 36));

            var iconButton = new Button
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(4, 0, 0, 0),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(238, 242, 247),
                ForeColor = Color.FromArgb(42, 74, 118),
                Text = "📂",
                Font = new Font("Segoe UI Symbol", 10F),
                TextAlign = ContentAlignment.MiddleCenter,
                Cursor = Cursors.Hand,
                TabStop = false
            };
            iconButton.Click += (_, _) => iconAction();
            layout.Controls.Add(textBox, 0, 0);
            layout.Controls.Add(iconButton, 1, 0);
        }
        else
        {
            layout.Controls.Add(textBox, 0, 0);
        }

        panel.Controls.Add(layout);
        return panel;
    }

    private void LoadConfiguration()
    {
        _sourceText.Text = _configuration.SourceDirectory;
        _sentText.Text = _configuration.SentDirectory;
        _logText.Text = _configuration.LogFile;
        _senderText.Text = _configuration.SenderAddress;
        _recipientText.Text = _configuration.RecipientAddress;
        var configuredMinutes = Math.Clamp(_configuration.ScanIntervalSeconds / 60, 1, 1440);
        _interval.Value = configuredMinutes;
        _configuration.ScanIntervalSeconds = configuredMinutes * 60;
        _scanTimer.Interval = _configuration.ScanIntervalSeconds * 1000;
        _nextScanAt = DateTime.Now.AddSeconds(_configuration.ScanIntervalSeconds);
        _startMinimized.Checked = _configuration.StartMinimized;
        _startMinimized.Text = "Start minimized to system tray";
        _monitor.Checked = _configuration.AutoMonitor;
        _monitor.CheckedChanged += (_, _) => UpdateMonitoringState();
        UpdateMonitoringState();
        UpdatePendingCount();

        // Initialize live file watching if the source directory is configured
        if (Directory.Exists(_configuration.SourceDirectory))
        {
            StartSourceWatcher();
        }
    }

    private void SaveConfiguration()
    {
        _configuration.SourceDirectory = _sourceText.Text.Trim();
        _configuration.SentDirectory = _sentText.Text.Trim();
        _configuration.LogFile = _logText.Text.Trim();
        _configuration.SenderAddress = _senderText.Text.Trim();
        _configuration.RecipientAddress = _recipientText.Text.Trim();
        _configuration.ScanIntervalSeconds = (int)_interval.Value * 60;
        _configuration.StartMinimized = _startMinimized.Checked;
        _configuration.AutoMonitor = _monitor.Checked;

        try
        {
            _configuration.Save();
            _scanTimer.Interval = _configuration.ScanIntervalSeconds * 1000;
            _nextScanAt = DateTime.Now.AddSeconds(_configuration.ScanIntervalSeconds);
            AddActivity("Settings saved.");
            _trayIcon.ShowBalloonTip(1500, "Settings saved", "The new configuration is now active.", ToolTipIcon.Info);

            if (_configuration.AutoMonitor)
            {
                _scanTimer.Stop();
                _scanTimer.Start();
                StartSourceWatcher();
                _ = RunScanAsync();
            }
            else
            {
                StopSourceWatcher();
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "Could not save settings", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private async Task RunScanAsync()
    {
        if (_scanInProgress) return;
        _scanInProgress = true;
        _sendNow.Enabled = false;
        _status.Text = "●  Checking for new files";
        _status.ForeColor = Color.FromArgb(157, 115, 31);

        var result = await Task.Run(() =>
        {
            SaveConfigurationForScan();
            return new OutlookAutomation(_configuration).SendPendingFiles();
        });

        _scanInProgress = false;
        _sendNow.Enabled = true;
        _status.Text = _monitor.Checked ? "●  Monitoring is active" : "●  Monitoring is paused";
        _status.ForeColor = _monitor.Checked ? Color.FromArgb(45, 115, 70) : Color.FromArgb(157, 115, 31);
        _lastScan.Text = $"Last scan: {DateTime.Now:MMM d, yyyy h:mm tt}";
        UpdatePendingCount();
        _nextScanAt = DateTime.Now.AddSeconds(_configuration.ScanIntervalSeconds);
        AddActivity(result);

        if (result.Contains("SENT and MOVED:", StringComparison.Ordinal))
        {
            _trayIcon.ShowBalloonTip(2000, "Receipt sent", "One or more expense receipts were delivered.", ToolTipIcon.Info);
        }
    }

    private async Task SettlePendingFilesAsync()
    {
        _settleTimer.Stop();
        if (_monitor.Checked) await RunScanAsync();
    }

    private void StartSourceWatcher()
    {
        _sourceWatcher?.Dispose();
        _sourceWatcher = null;

        if (!_monitor.Checked) return;

        try
        {
            Directory.CreateDirectory(_configuration.SourceDirectory);
            _sourceWatcher = new FileSystemWatcher(_configuration.SourceDirectory)
            {
                IncludeSubdirectories = false,
                EnableRaisingEvents = true,
                NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite | NotifyFilters.CreationTime
            };
            _sourceWatcher.Created += SourceFileChanged;
            _sourceWatcher.Renamed += (_, _) => QueueImmediateScan();
        }
        catch (Exception ex)
        {
            AddActivity($"Live folder watcher unavailable: {ex.Message}");
        }
    }

    private void StopSourceWatcher()
    {
        if (_sourceWatcher is null) return;
        _sourceWatcher.EnableRaisingEvents = false;
        _sourceWatcher.Dispose();
        _sourceWatcher = null;
    }

    private void SourceFileChanged(object sender, FileSystemEventArgs e)
    {
        if (!_observedFiles.Add(e.FullPath)) return;
        QueueImmediateScan();
    }

    private void QueueImmediateScan()
    {
        if (InvokeRequired)
        {
            BeginInvoke(QueueImmediateScan);
            return;
        }

        _settleTimer.Stop();
        _settleTimer.Start();
    }

    private void MainForm_DragEnter(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true)
            e.Effect = DragDropEffects.Copy;
    }

    private void MainForm_DragDrop(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetData(DataFormats.FileDrop) is not string[] files) return;

        Directory.CreateDirectory(_configuration.SourceDirectory);
        foreach (var file in files.Where(File.Exists))
        {
            var destination = ExpenseFileOperations.GetUniqueDestination(
                _configuration.SourceDirectory,
                Path.GetFileName(file));

            try
            {
                File.Copy(file, destination, overwrite: false);
                AddActivity($"Added by drop: {Path.GetFileName(destination)}");
            }
            catch (Exception ex)
            {
                AddActivity($"Could not add dropped file '{Path.GetFileName(file)}': {ex.Message}");
            }
        }

        UpdatePendingCount();
        QueueImmediateScan();
    }

    private void SaveConfigurationForScan()
    {
        _configuration.SourceDirectory = _sourceText.Text.Trim();
        _configuration.SentDirectory = _sentText.Text.Trim();
        _configuration.LogFile = _logText.Text.Trim();
        _configuration.SenderAddress = _senderText.Text.Trim();
        _configuration.RecipientAddress = _recipientText.Text.Trim();
        _configuration.ScanIntervalSeconds = (int)_interval.Value * 60;
        _configuration.StartMinimized = _startMinimized.Checked;
        _configuration.AutoMonitor = _monitor.Checked;
    }

    private void AddActivity(string message)
    {
        if (InvokeRequired)
        {
            BeginInvoke(() => AddActivity(message));
            return;
        }

        _activity.AppendText(Environment.NewLine + $"[{DateTime.Now:HH:mm:ss}] {message}");
        _activity.SelectionStart = _activity.Text.Length;
        _activity.ScrollToCaret();
    }

    private void HideToTray(bool showNotification = true)
    {
        Hide();
        WindowState = FormWindowState.Normal;
        _trayIcon.Visible = true;
        if (showNotification)
            _trayIcon.ShowBalloonTip(1500, "Expense Receipt Sender", "Running in the system tray.", ToolTipIcon.Info);
    }

    private void RestoreWindow()
    {
        Show();
        WindowState = FormWindowState.Normal;
        Activate();
    }

    private void ExitApplication()
    {
        _allowClose = true;
        _scanTimer.Stop();
        _trayIcon.Visible = false;
        Close();
    }

    private void UpdateMonitoringState()
    {
        _status.Text = _monitor.Checked ? "●  Monitoring is active" : "●  Monitoring is paused";
        _status.ForeColor = _monitor.Checked ? Color.FromArgb(45, 115, 70) : Color.FromArgb(157, 115, 31);
        _headerStatus.Text = _monitor.Checked ? "Monitoring active" : "Monitoring paused";
        _headerStatus.ForeColor = _monitor.Checked ? Color.FromArgb(207, 243, 219) : Color.FromArgb(255, 232, 188);
        _headerStatus.BackColor = _monitor.Checked ? Color.FromArgb(57, 95, 74) : Color.FromArgb(118, 91, 43);
        _pauseMenuItem.Text = _monitor.Checked ? "Pause monitoring" : "Resume monitoring";
        _trayIcon.Text = _monitor.Checked ? "Expense Receipt Sender — Monitoring" : "Expense Receipt Sender — Paused";

        if (_monitor.Checked) StartSourceWatcher();
        else StopSourceWatcher();
    }

    private void ToggleMonitoringFromTray()
    {
        _monitor.Checked = !_monitor.Checked;
        if (_monitor.Checked) _scanTimer.Start();
        else _scanTimer.Stop();
        SaveConfiguration();
        _trayIcon.ShowBalloonTip(1500, "Expense Receipt Sender", _monitor.Checked ? "Monitoring resumed." : "Monitoring paused.", ToolTipIcon.Info);
    }

    private void UpdatePendingCount()
    {
        try
        {
            var files = Directory.Exists(_configuration.SourceDirectory)
                ? Directory.EnumerateFiles(_configuration.SourceDirectory, "*", SearchOption.TopDirectoryOnly)
                    .Select(path => new FileInfo(path)).OrderByDescending(file => file.LastWriteTime).ToArray()
                : Array.Empty<FileInfo>();

            _pendingCount.Text = $"{files.Length} pending";
            _pendingFiles.BeginUpdate();
            _pendingFiles.Items.Clear();
            foreach (var file in files.Take(12))
            {
                var item = new ListViewItem(file.Name);
                item.SubItems.Add(FormatFileSize(file.Length));
                item.SubItems.Add(file.LastWriteTime.ToString("MMM d, h:mm tt"));
                _pendingFiles.Items.Add(item);
            }
            _pendingFiles.EndUpdate();
        }
        catch
        {
            _pendingCount.Text = "Queue unavailable";
            _pendingFiles.Items.Clear();
        }
    }

    private static string FormatFileSize(long bytes)
    {
        if (bytes < 1024) return $"{bytes} B";
        if (bytes < 1024 * 1024) return $"{bytes / 1024.0:0.0} KB";
        return $"{bytes / 1024.0 / 1024.0:0.1} MB";
    }

    private void UpdateCountdown()
    {
        var remaining = _nextScanAt - DateTime.Now;
        _nextScan.Text = remaining.TotalSeconds <= 0
            ? "Scan now"
            : $"{Math.Max(0, remaining.Hours)}h {remaining.Minutes}m {remaining.Seconds}s";
        _nextScan.ForeColor = remaining.TotalSeconds <= 0
            ? Color.FromArgb(42, 74, 118)
            : Color.FromArgb(91, 103, 116);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            StopSourceWatcher();
            _settleTimer.Dispose();
            _scanTimer.Dispose();
            _countdownTimer.Dispose();
            _trayIcon.Dispose();
            _trayMenu.Dispose();
        }
        base.Dispose(disposing);
    }

    private static Icon LoadApplicationIcon()
    {
        var iconPath = Path.Combine(AppContext.BaseDirectory, "app.ico");
        return File.Exists(iconPath) ? new Icon(iconPath) : Icon.ExtractAssociatedIcon(Application.ExecutablePath)!;
    }

    private void OpenFolder(string path, string folderName)
    {
        try
        {
            if (Directory.Exists(path))
            {
                var explorer = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe");
                System.Diagnostics.Process.Start(explorer, path);
                AddActivity($"Opened {folderName}.");
            }
            else
            {
                MessageBox.Show($"The {folderName} does not exist.", "Folder not found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error opening {folderName}: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void OpenLogLocation()
    {
        try
        {
            var logFilePath = _logText.Text.Trim();
            if (File.Exists(logFilePath))
            {
                var explorer = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe");
                System.Diagnostics.Process.Start(explorer, $"/select,\"{logFilePath}\"");
                AddActivity("Opened log file location.");
            }
            else
            {
                MessageBox.Show("Log file does not exist.", "File not found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error opening log file location: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
