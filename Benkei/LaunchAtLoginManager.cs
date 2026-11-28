using System;
using Microsoft.Win32;

namespace Benkei
{
    internal interface ILaunchAtLoginStore
    {
        string GetRunCommand();
        void SetRunCommand(string command);
        void DeleteRunCommand();
        bool GetDefaultApplied();
        void SetDefaultApplied();
    }

    internal sealed class RegistryLaunchAtLoginStore : ILaunchAtLoginStore
    {
        private const string RunSubKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        private const string AppSettingsSubKeyPath = @"Software\Benkei";
        private const string RunValueName = "Benkei";
        private const string DefaultAppliedValueName = "LaunchAtLoginDefaultApplied";

        public string GetRunCommand()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(RunSubKeyPath, writable: false))
            {
                return key?.GetValue(RunValueName) as string;
            }
        }

        public void SetRunCommand(string command)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(RunSubKeyPath))
            {
                key?.SetValue(RunValueName, command, RegistryValueKind.String);
            }
        }

        public void DeleteRunCommand()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(RunSubKeyPath, writable: true))
            {
                key?.DeleteValue(RunValueName, throwOnMissingValue: false);
            }
        }

        public bool GetDefaultApplied()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(AppSettingsSubKeyPath, writable: false))
            {
                var value = key?.GetValue(DefaultAppliedValueName);
                return value is int intValue && intValue != 0;
            }
        }

        public void SetDefaultApplied()
        {
            using (var key = Registry.CurrentUser.CreateSubKey(AppSettingsSubKeyPath))
            {
                key?.SetValue(DefaultAppliedValueName, 1, RegistryValueKind.DWord);
            }
        }
    }

    internal sealed class LaunchAtLoginManager
    {
        private readonly ILaunchAtLoginStore _store;
        private readonly Func<string> _executablePathProvider;

        public LaunchAtLoginManager(ILaunchAtLoginStore store, Func<string> executablePathProvider)
        {
            _store = store ?? throw new ArgumentNullException(nameof(store));
            _executablePathProvider = executablePathProvider ?? throw new ArgumentNullException(nameof(executablePathProvider));
        }

        public static LaunchAtLoginManager CreateDefault(Func<string> executablePathProvider)
        {
            return new LaunchAtLoginManager(new RegistryLaunchAtLoginStore(), executablePathProvider);
        }

        public bool IsEnabled
        {
            get
            {
                try
                {
                    return !string.IsNullOrWhiteSpace(_store.GetRunCommand());
                }
                catch (Exception ex)
                {
                    Logger.Log($"[LaunchAtLogin] 状態取得に失敗: {ex.Message}");
                    return false;
                }
            }
        }

        public bool SetEnabled(bool enabled)
        {
            try
            {
                if (enabled)
                {
                    var exePath = _executablePathProvider();
                    if (string.IsNullOrWhiteSpace(exePath))
                    {
                        Logger.Log("[LaunchAtLogin] 実行ファイルパスを取得できないため登録をスキップ");
                        return false;
                    }

                    _store.SetRunCommand($"\"{exePath}\"");
                    Logger.Log("[LaunchAtLogin] ログイン時の自動起動を登録");
                }
                else
                {
                    _store.DeleteRunCommand();
                    Logger.Log("[LaunchAtLogin] ログイン時の自動起動を解除");
                }

                return true;
            }
            catch (Exception ex)
            {
                Logger.Log($"[LaunchAtLogin] 設定変更に失敗: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 初回起動時のみ自動起動を有効化し、以降はユーザーの選択を尊重する（Benkei2 と同等の挙動）。
        /// </summary>
        public void ApplyDefaultIfNeeded()
        {
            try
            {
                if (_store.GetDefaultApplied())
                {
                    return;
                }

                _store.SetDefaultApplied();
                SetEnabled(true);
            }
            catch (Exception ex)
            {
                Logger.Log($"[LaunchAtLogin] 初期設定の適用に失敗: {ex.Message}");
            }
        }
    }
}
