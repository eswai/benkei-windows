using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Benkei
{
    public partial class Form1 : Form
    {
        private KeyboardInterceptor _interceptor;
        private NotifyIcon _notifyIcon;
        private ContextMenuStrip _trayMenu;
        private bool _isExiting;
        private ToolStripMenuItem _toggleConversionMenuItem;
        private ToolStripMenuItem _launchAtLoginMenuItem;
        private LaunchAtLoginManager _launchAtLogin;
        private Icon _activeTrayIcon;
        private Icon _inactiveTrayIcon;
        private bool _conversionEnabled = true;
        private string _configPath;
        private const int MaxLogLines = 200;

        public Form1()
        {
            InitializeComponent();
            Logger.SetSink(Log);
            _launchAtLogin = LaunchAtLoginManager.CreateDefault(() => Application.ExecutablePath);
            InitializeTrayComponents();
            Load += OnLoaded;
            FormClosing += OnClosing;
            Resize += OnResized;
        }

        private void OnLoaded(object sender, EventArgs e)
        {
            try
            {
                Log("フォームロード開始");
                var configPath = ResolveConfigPath();
                _configPath = configPath;
                Log($"設定ファイル: {configPath}");
                var alphabetConfigPath = ResolveAlphabetConfigPath();
                Log($"アルファベット設定: {alphabetConfigPath}");
                var loader = new NaginataConfigLoader();
                var imeOnRules = loader.Load(configPath);
                Log($"IME ONルール読み込み完了: {imeOnRules.Count}件");
                var imeOffRules = loader.Load(alphabetConfigPath);
                Log($"IME OFFルール読み込み完了: {imeOffRules.Count}件");
                var imeOnEngine = new NaginataEngine(imeOnRules);
                var imeOffEngine = new NaginataEngine(imeOffRules);
                _interceptor = new KeyboardInterceptor(imeOnEngine, imeOffEngine, OnConversionStateChanged);
                _interceptor.Start();
                _interceptor.SetConversionEnabled(_conversionEnabled);
                Log("キーボードフック開始");
                _launchAtLogin.ApplyDefaultIfNeeded();
                if (_toggleConversionMenuItem != null)
                {
                    _toggleConversionMenuItem.Enabled = true;
                }
                UpdateConversionUiState();
                UpdateLaunchAtLoginUiState();
                HideToTray();
            }
            catch (Exception ex)
            {
                Log($"エラー: {ex.Message}");
                Log($"スタックトレース: {ex.StackTrace}");
                statusLabel.Text = "エラー: 設定を読み込めませんでした";
                MessageBox.Show(this, ex.Message, "Benkei", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnClosing(object sender, FormClosingEventArgs e)
        {
            if (!_isExiting && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                HideToTray();
                return;
            }

            Log("フォームクローズ開始");
            _interceptor?.Dispose();
            Log("キーボードフック停止");
            if (_notifyIcon != null)
            {
                _notifyIcon.Visible = false;
                _notifyIcon.Dispose();
            }
            _trayMenu?.Dispose();
            _inactiveTrayIcon?.Dispose();
            _activeTrayIcon?.Dispose();
        }

        private static string ResolveConfigPath()
        {
            var baseDir = AppDomain.CurrentDomain.BaseDirectory;
            var candidate = Path.Combine(baseDir, "Naginata.yaml");
            if (File.Exists(candidate))
            {
                return candidate;
            }

            throw new FileNotFoundException("Naginata.yaml が見つかりません。", candidate);
        }

        private static string ResolveAlphabetConfigPath()
        {
            var baseDir = AppDomain.CurrentDomain.BaseDirectory;
            var candidate = Path.Combine(baseDir, "alphabet.yaml");
            if (File.Exists(candidate))
            {
                return candidate;
            }

            throw new FileNotFoundException("alphabet.yaml が見つかりません。", candidate);
        }

        private void InitializeTrayComponents()
        {
            _activeTrayIcon = Properties.Resources.NaginataTrayIcon;
            _inactiveTrayIcon = TrayIconFactory.CreateInactiveIcon(_activeTrayIcon);

            _trayMenu = new ContextMenuStrip();
            _trayMenu.Opening += OnTrayMenuOpening;
            var showMenuItem = new ToolStripMenuItem("状態を表示", null, OnTrayShowClick);
            _toggleConversionMenuItem = new ToolStripMenuItem("薙刀式かな入力", null, OnToggleConversionClick)
            {
                CheckOnClick = false,
                Checked = true,
                Enabled = false
            };
            _launchAtLoginMenuItem = new ToolStripMenuItem("ログイン時に起動", null, OnToggleLaunchAtLoginClick)
            {
                CheckOnClick = false,
                Checked = _launchAtLogin.IsEnabled
            };
            var exitMenuItem = new ToolStripMenuItem("終了", null, OnTrayExitClick);
            _trayMenu.Items.Add(showMenuItem);
            _trayMenu.Items.Add(_toggleConversionMenuItem);
            _trayMenu.Items.Add(_launchAtLoginMenuItem);
            _trayMenu.Items.Add(new ToolStripSeparator());
            _trayMenu.Items.Add(exitMenuItem);

            _notifyIcon = new NotifyIcon
            {
                Icon = _activeTrayIcon,
                Text = "Benkei",
                Visible = false,
                ContextMenuStrip = _trayMenu
            };
            _notifyIcon.DoubleClick += OnTrayShowClick;
        }

        private void OnTrayMenuOpening(object sender, System.ComponentModel.CancelEventArgs e)
        {
            UpdateConversionUiState();
            UpdateLaunchAtLoginUiState();
        }

        private void OnToggleConversionClick(object sender, EventArgs e)
        {
            ToggleConversion();
        }

        private void OnToggleLaunchAtLoginClick(object sender, EventArgs e)
        {
            _launchAtLogin.SetEnabled(!_launchAtLogin.IsEnabled);
            UpdateLaunchAtLoginUiState();
        }

        private void OnTrayShowClick(object sender, EventArgs e)
        {
            ShowFromTray();
        }

        private void OnTrayExitClick(object sender, EventArgs e)
        {
            ExitFromTray();
        }

        private void ExitFromTray()
        {
            _isExiting = true;
            if (_notifyIcon != null)
            {
                _notifyIcon.Visible = false;
            }
            Close();
        }

        private void HideToTray()
        {
            if (_notifyIcon == null)
            {
                return;
            }

            _notifyIcon.Visible = true;
            if (WindowState != FormWindowState.Minimized)
            {
                WindowState = FormWindowState.Minimized;
            }
            ShowInTaskbar = false;
            Hide();
        }

        private void ShowFromTray()
        {
            Show();
            ShowInTaskbar = true;
            WindowState = FormWindowState.Normal;
            Activate();
        }

        private void OnResized(object sender, EventArgs e)
        {
            if (WindowState == FormWindowState.Minimized && !_isExiting)
            {
                HideToTray();
            }
        }

        private void ToggleConversion()
        {
            if (_interceptor == null)
            {
                return;
            }

            _conversionEnabled = !_conversionEnabled;
            _interceptor.SetConversionEnabled(_conversionEnabled);
        }

        private void OnConversionStateChanged(bool enabled)
        {
            if (InvokeRequired)
            {
                BeginInvoke(new Action<bool>(OnConversionStateChanged), enabled);
                return;
            }

            _conversionEnabled = enabled;
            UpdateConversionUiState();
        }

        private void UpdateConversionUiState()
        {
            var target = string.IsNullOrWhiteSpace(_configPath)
                ? "Naginata.yaml を読み込みます"
                : _configPath;

            statusLabel.Text = _conversionEnabled
                ? $"動作中: {target}"
                : $"停止中: {target}";

            if (_toggleConversionMenuItem != null)
            {
                _toggleConversionMenuItem.Checked = _conversionEnabled;
                _toggleConversionMenuItem.Text = "薙刀式かな入力";
            }

            if (_notifyIcon != null)
            {
                _notifyIcon.Icon = _conversionEnabled ? _activeTrayIcon : _inactiveTrayIcon;
                _notifyIcon.Text = _conversionEnabled ? "Benkei (変換ON)" : "Benkei (変換OFF)";
            }
        }

        private void UpdateLaunchAtLoginUiState()
        {
            if (_launchAtLoginMenuItem != null && _launchAtLogin != null)
            {
                _launchAtLoginMenuItem.Checked = _launchAtLogin.IsEnabled;
            }
        }

        private void Log(string message)
        {
            var formatted = $"[Benkei] {message}";
            Console.WriteLine(formatted);
            AppendLog(formatted);
        }

        private void AppendLog(string message)
        {
            if (IsDisposed || Disposing)
            {
                return;
            }

            if (InvokeRequired)
            {
                try
                {
                    BeginInvoke(new Action<string>(AppendLog), message);
                }
                catch (ObjectDisposedException)
                {
                }
                return;
            }

            if (IsDisposed || logTextBox.IsDisposed)
            {
                return;
            }

            var line = $"{DateTime.Now:HH:mm:ss} {message}";
            logTextBox.AppendText(line + Environment.NewLine);

            var lines = logTextBox.Lines;
            if (lines.Length > MaxLogLines)
            {
                var trimmed = lines.Skip(lines.Length - MaxLogLines).ToArray();
                logTextBox.Lines = trimmed;
            }

            logTextBox.SelectionStart = logTextBox.Text.Length;
            logTextBox.ScrollToCaret();
        }
    }
}
