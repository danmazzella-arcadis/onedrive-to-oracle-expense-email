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
    private readonly NotifyIcon _trayIcon;
    private readonly ContextMenuStrip _trayMenu;
    private ToolStripMenuItem _pauseMenuItem = null!;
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
    private readonly RichTextBox _activity = new();
    private readonly Button _sendNow = new();
    private readonly Button _save = new();
    private readonly Button _minimizeToTray = new();
    private bool _allowClose;

    public MainForm()
    {
        _configuration = AppConfiguration.Load();
        Text = "Expense Receipt Sender";
        ClientSize = new Size(860, 620);
        MinimumSize = new Size(760, 560);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.FromArgb(245, 248, 251);
        Font = new Font("Segoe UI", 9F);
        Icon = LoadApplicationIcon();

        _scanTimer = new System.Windows.Forms.Timer { Interval = 3600 * 1000 };
        _scanTimer.Tick += async (_, _) =>
        {
            if (_monitor.Checked) await RunScanAsync();
        };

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

        _scanTimer.Start();
    }

    private void BuildInterface()
    {
        var header = new Panel { Dock = DockStyle.Top, Height = 92, BackColor = Color.FromArgb(42, 74, 118) };
        var title = new Label { Text = "Expense Receipt Sender", Font = new Font("Segoe UI Semibold", 18F), ForeColor = Color.White, Location = new Point(28, 17), AutoSize = true };
        var subtitle = new Label { Text = "Automatic OneDrive to Oracle receipt delivery", Font = new Font("Segoe UI", 9F), ForeColor = Color.FromArgb(205, 218, 235), Location = new Point(30, 55), AutoSize = true };
        header.Controls.Add(title);
        header.Controls.Add(subtitle);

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
        layout.Controls.Add(CreateFieldRow(_sourceText), 1, 0);
        layout.Controls.Add(CreateLabel("Sent folder"), 0, 1);
        layout.Controls.Add(CreateFieldRow(_sentText), 1, 1);
        layout.Controls.Add(CreateLabel("Log file"), 0, 2);
        layout.Controls.Add(CreateFieldRow(_logText), 1, 2);
        layout.Controls.Add(CreateLabel("Sender"), 0, 3);
        layout.Controls.Add(CreateFieldRow(_senderText), 1, 3);
        layout.Controls.Add(CreateLabel("Recipient"), 0, 4);
        layout.Controls.Add(CreateFieldRow(_recipientText), 1, 4);
        layout.Controls.Add(CreateLabel("Scan interval"), 0, 5);

        _interval.Minimum = 3600;
        _interval.Maximum = 3600;
        _interval.Value = 3600;
        _interval.Enabled = false;
        _interval.Width = 90;
        _interval.DecimalPlaces = 0;
        var intervalRow = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(0, 4, 0, 0) };
        intervalRow.Controls.Add(_interval);
        intervalRow.Controls.Add(new Label { Text = "hourly", AutoSize = true, Margin = new Padding(6, 6, 0, 0) });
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
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var statusCard = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(228, 238, 230) };
        _status.Text = "●  Monitoring is active";
        _status.ForeColor = Color.FromArgb(45, 115, 70);
        _status.Font = new Font("Segoe UI Semibold", 11F);
        _status.Dock = DockStyle.Fill;
        _status.TextAlign = ContentAlignment.MiddleCenter;
        statusCard.Controls.Add(_status);

        _lastScan.Text = "Last scan: waiting";
        _lastScan.ForeColor = Color.FromArgb(91, 103, 116);
        _lastScan.Dock = DockStyle.Fill;
        _lastScan.TextAlign = ContentAlignment.MiddleLeft;

        var info = new Label { Text = "Recent activity", Dock = DockStyle.Fill, Font = new Font("Segoe UI Semibold", 9F), TextAlign = ContentAlignment.BottomLeft };
        _activity.ReadOnly = true;
        _activity.BorderStyle = BorderStyle.None;
        _activity.BackColor = Color.White;
        _activity.Dock = DockStyle.Fill;
        _activity.AppendText("Ready. Files will appear here after a scan.");

        layout.Controls.Add(statusCard, 0, 0);
        layout.Controls.Add(_lastScan, 0, 1);
        layout.Controls.Add(info, 0, 2);
        layout.Controls.Add(_activity, 0, 3);
        box.Controls.Add(layout);
        return box;
    }

    private static Label CreateLabel(string text) => new() { Text = text, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };

    private static Panel CreateFieldRow(TextBox textBox)
    {
        textBox.Dock = DockStyle.Fill;
        var panel = new Panel { Dock = DockStyle.Fill };
        panel.Controls.Add(textBox);
        textBox.SetBounds(0, 4, 250, 27);
        textBox.Height = 27;
        textBox.Width = 260;
        textBox.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
        return panel;
    }

    private void LoadConfiguration()
    {
        _sourceText.Text = _configuration.SourceDirectory;
        _sentText.Text = _configuration.SentDirectory;
        _logText.Text = _configuration.LogFile;
        _senderText.Text = _configuration.SenderAddress;
        _recipientText.Text = _configuration.RecipientAddress;
        _interval.Value = 3600;
        _configuration.ScanIntervalSeconds = 3600;
        _startMinimized.Checked = _configuration.StartMinimized;
        _startMinimized.Text = "Start minimized to system tray";
        _monitor.Checked = _configuration.AutoMonitor;
        _monitor.CheckedChanged += (_, _) => UpdateMonitoringState();
        UpdateMonitoringState();
    }

    private void SaveConfiguration()
    {
        _configuration.SourceDirectory = _sourceText.Text.Trim();
        _configuration.SentDirectory = _sentText.Text.Trim();
        _configuration.LogFile = _logText.Text.Trim();
        _configuration.SenderAddress = _senderText.Text.Trim();
        _configuration.RecipientAddress = _recipientText.Text.Trim();
        _configuration.ScanIntervalSeconds = 3600;
        _configuration.StartMinimized = _startMinimized.Checked;
        _configuration.AutoMonitor = _monitor.Checked;

        try
        {
            _configuration.Save();
            _scanTimer.Interval = 3600 * 1000;
            AddActivity("Settings saved.");
            _trayIcon.ShowBalloonTip(1500, "Settings saved", "The new configuration is now active.", ToolTipIcon.Info);
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "Could not save settings", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private async Task RunScanAsync()
    {
        if (_sendNow.Enabled == false) return;
        _sendNow.Enabled = false;
        _status.Text = "●  Checking for new files";
        _status.ForeColor = Color.FromArgb(157, 115, 31);

        var result = await Task.Run(() =>
        {
            SaveConfigurationForScan();
            return new OutlookAutomation(_configuration).SendPendingFiles();
        });

        _sendNow.Enabled = true;
        _status.Text = _monitor.Checked ? "●  Monitoring is active" : "●  Monitoring is paused";
        _status.ForeColor = _monitor.Checked ? Color.FromArgb(45, 115, 70) : Color.FromArgb(157, 115, 31);
        _lastScan.Text = $"Last scan: {DateTime.Now:MMM d, yyyy h:mm tt}";
        AddActivity(result);
    }

    private void SaveConfigurationForScan()
    {
        _configuration.SourceDirectory = _sourceText.Text.Trim();
        _configuration.SentDirectory = _sentText.Text.Trim();
        _configuration.LogFile = _logText.Text.Trim();
        _configuration.SenderAddress = _senderText.Text.Trim();
        _configuration.RecipientAddress = _recipientText.Text.Trim();
        _configuration.ScanIntervalSeconds = (int)_interval.Value;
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
        {
            _trayIcon.ShowBalloonTip(1500, "Expense Receipt Sender", "Running in the system tray.", ToolTipIcon.Info);
        }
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
        _pauseMenuItem.Text = _monitor.Checked ? "Pause monitoring" : "Resume monitoring";
        _trayIcon.Text = _monitor.Checked
            ? "Expense Receipt Sender — Monitoring"
            : "Expense Receipt Sender — Paused";
    }

    private void ToggleMonitoringFromTray()
    {
        _monitor.Checked = !_monitor.Checked;
        if (_monitor.Checked) _scanTimer.Start();
        else _scanTimer.Stop();
        SaveConfiguration();
        _trayIcon.ShowBalloonTip(
            1500,
            "Expense Receipt Sender",
            _monitor.Checked ? "Monitoring resumed." : "Monitoring paused.",
            ToolTipIcon.Info);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _scanTimer.Dispose();
            _trayIcon.Dispose();
            _trayMenu.Dispose();
        }
        base.Dispose(disposing);
    }

    private static Icon LoadApplicationIcon()
    {
        var iconPath = Path.Combine(AppContext.BaseDirectory, "app.ico");
        return File.Exists(iconPath)
            ? new Icon(iconPath)
            : Icon.ExtractAssociatedIcon(Application.ExecutablePath)!;
    }
}
