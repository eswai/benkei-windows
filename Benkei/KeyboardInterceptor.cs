using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace Benkei
{
    internal struct KeyEventData
    {
        public int KeyCode;
        public bool IsKeyDown;
        public bool IsKeyUp;
        public bool UseImeOnEngine;
    }

    internal sealed class KeyboardInterceptor : IDisposable
    {
        private readonly NaginataEngine _imeOnEngine;
        private readonly NaginataEngine _imeOffEngine;
        private readonly KeyActionExecutor _executor;
        private readonly Action<bool> _conversionStateChanged;
        private readonly object _stateLock = new object();
        private readonly HashSet<int> _pressedPhysicalKeys = new HashSet<int>();
        private readonly Dictionary<int, bool> _keyEngineBindings = new Dictionary<int, bool>();
        private readonly HashSet<int> _pressedModifiers = new HashSet<int>();
        private readonly LowLevelKeyboardProc _callback;
        private IntPtr _hookHandle = IntPtr.Zero;
        private bool _allowRepeat;
        private bool _isRepeating;
        private int _repeatTargetKey;
        private bool _hasLastInputMode;
        private bool _lastJapaneseInputActive;
        private volatile bool _conversionEnabled = true;
        private readonly ConcurrentQueue<KeyEventData> _keyEventQueue = new ConcurrentQueue<KeyEventData>();
        private readonly AutoResetEvent _keyEventSignal = new AutoResetEvent(false);
        private Thread _workerThread;
        private volatile bool _workerRunning;

        public KeyboardInterceptor(NaginataEngine imeOnEngine, NaginataEngine imeOffEngine, Action<bool> conversionStateChanged = null)
        {
            _imeOnEngine = imeOnEngine ?? throw new ArgumentNullException(nameof(imeOnEngine));
            _imeOffEngine = imeOffEngine ?? throw new ArgumentNullException(nameof(imeOffEngine));
            _conversionStateChanged = conversionStateChanged;
            _callback = HookCallback;
            _executor = new KeyActionExecutor(SetRepeatAllowed, () => ResetStateInternal(releaseLatchedKeys: false));
        }

        public void Start()
        {
            if (_hookHandle != IntPtr.Zero)
            {
                return;
            }

            IntPtr moduleHandle;
            using (var process = Process.GetCurrentProcess())
            {
                using (var module = process.MainModule)
                {
                    var moduleName = module != null ? module.ModuleName : null;
                    moduleHandle = GetModuleHandle(moduleName);
                }
            }

            if (moduleHandle == IntPtr.Zero)
            {
                moduleHandle = GetModuleHandle(null);
            }

            _hookHandle = SetWindowsHookEx(WhKeyboardLl, _callback, moduleHandle, 0);
            if (_hookHandle == IntPtr.Zero)
            {
                throw new InvalidOperationException("Failed to install keyboard hook.");
            }

            // ワーカースレッドの起動
            _workerRunning = true;
            _workerThread = new Thread(ProcessKeyEventQueue)
            {
                IsBackground = true,
                Name = "KeyEventProcessor"
            };
            _workerThread.Start();
            Logger.Log("[Interceptor] ワーカースレッド起動");
        }

        public void Stop()
        {
            if (_hookHandle == IntPtr.Zero)
            {
                return;
            }

            UnhookWindowsHookEx(_hookHandle);
            _hookHandle = IntPtr.Zero;

            // ワーカースレッドの停止
            _workerRunning = false;
            _keyEventSignal.Set();
            if (_workerThread != null && _workerThread.IsAlive)
            {
                if (!_workerThread.Join(1000))
                {
                    Logger.Log("[Interceptor] ワーカースレッド停止タイムアウト");
                }
            }
            Logger.Log("[Interceptor] ワーカースレッド停止");

            ResetStateInternal();
        }

        public void Dispose()
        {
            Stop();
            _keyEventSignal?.Dispose();
        }

        public void SetConversionEnabled(bool enabled)
        {
            var previous = _conversionEnabled;
            _conversionEnabled = enabled;

            if (!enabled)
            {
                Logger.Log("[Interceptor] 入力変換 OFF");
                ResetStateInternal(releaseLatchedKeys: true);
            }
            else if (!previous && enabled)
            {
                Logger.Log("[Interceptor] 入力変換 ON");
                ResetStateInternal(releaseLatchedKeys: false);
            }

            _conversionStateChanged?.Invoke(enabled);
        }

        public bool GetConversionEnabled() => _conversionEnabled;

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode < 0)
            {
                return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
            }

            try
            {
                var message = wParam.ToInt32();
                var isKeyDown = message == WmKeydown || message == WmSyskeydown;
                var isKeyUp = message == WmKeyup || message == WmSyskeyup;

                if (!isKeyDown && !isKeyUp)
                {
                    return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                }

                var hookData = Marshal.PtrToStructure<KbdLlHookStruct>(lParam);
                var keyCode = hookData.vkCode;

                // Skip events sent by ourselves
                if (hookData.dwExtraInfo == BenkeiMarker)
                {
                    return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                }

                if (TryUpdateModifierState(keyCode, isKeyDown, isKeyUp))
                {
                    return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                }

                PruneStaleModifiers();

                // サスペンド中でも Ctrl+Shift+1 で再開できるよう先に判定する
                if (TryHandleConversionToggle(keyCode, isKeyDown))
                {
                    return (IntPtr)1;
                }

                if (!_conversionEnabled)
                {
                    return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                }

                // 修飾キー押下中は QWERTY 素通しとし、取りこぼしによる押しっぱなしを防ぐため押下状態を捨てる
                if (IsAnyModifierPressed)
                {
                    ResetStateInternal(releaseLatchedKeys: false);
                    return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                }

                var isJapaneseInputActive = ImeUtility.IsJapaneseInputActive();
                if (isJapaneseInputActive)
                {
                    if (!_imeOnEngine.IsNaginataKey(keyCode))
                    {
                        return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                    }
                }
                else
                {
                    if (!_imeOffEngine.IsConversionKey(keyCode))
                    {
                        return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                    }
                }

                lock (_stateLock)
                {
                    if (_hasLastInputMode && _lastJapaneseInputActive != isJapaneseInputActive)
                    {
                        if (isKeyDown || !_keyEngineBindings.ContainsKey(keyCode))
                        {
                            ResetStateLocked();
                        }
                    }

                    _lastJapaneseInputActive = isJapaneseInputActive;
                    _hasLastInputMode = true;

                    bool useImeOnEngine;
                    if (_keyEngineBindings.TryGetValue(keyCode, out var existingBinding))
                    {
                        useImeOnEngine = existingBinding;
                    }
                    else
                    {
                        if (!isKeyDown)
                        {
                            return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                        }

                        useImeOnEngine = isJapaneseInputActive;
                        _keyEngineBindings[keyCode] = useImeOnEngine;
                    }

                    var targetEngine = useImeOnEngine ? _imeOnEngine : _imeOffEngine;
                    if (targetEngine == null)
                    {
                        _keyEngineBindings.Remove(keyCode);
                        return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                    }

                    if (isKeyDown)
                    {
                        if (!_pressedPhysicalKeys.Add(keyCode))
                        {
                            _isRepeating = true;
                        }
                        else
                        {
                            _isRepeating = false;
                            _repeatTargetKey = keyCode;
                        }

                        if (_isRepeating && (!_allowRepeat || keyCode != _repeatTargetKey))
                        {
                            Logger.LogVerbose($"[Interceptor] リピートブロック: {keyCode}");
                            return (IntPtr)1;
                        }

                        Logger.LogVerbose($"[Interceptor] KeyDown: {keyCode}");
                        _keyEventQueue.Enqueue(new KeyEventData { KeyCode = keyCode, IsKeyDown = true, IsKeyUp = false, UseImeOnEngine = useImeOnEngine });
                        _keyEventSignal.Set();
                        return (IntPtr)1;
                    }

                    if (isKeyUp)
                    {
                        if (!_pressedPhysicalKeys.Contains(keyCode))
                        {
                            _keyEngineBindings.Remove(keyCode);
                            return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
                        }

                        _pressedPhysicalKeys.Remove(keyCode);

                        if (_isRepeating && keyCode == _repeatTargetKey)
                        {
                            RemoveQueuedKeyDowns(keyCode);
                            Logger.LogVerbose($"[Interceptor] リピート解除 & 対象キーのキュークリア: {keyCode}");
                        }

                        if (keyCode == _repeatTargetKey)
                        {
                            _isRepeating = false;
                            _allowRepeat = false;
                            _repeatTargetKey = 0;
                        }

                        Logger.LogVerbose($"[Interceptor] KeyUp: {keyCode}");
                        _keyEngineBindings.Remove(keyCode);
                        _keyEventQueue.Enqueue(new KeyEventData { KeyCode = keyCode, IsKeyDown = false, IsKeyUp = true, UseImeOnEngine = useImeOnEngine });

                        _keyEventSignal.Set();
                        return (IntPtr)1;
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Log($"[Interceptor] フックエラー: {ex.Message}");
                Logger.Log($"[Interceptor] スタックトレース: {ex.StackTrace}");
                ResetStateInternal(releaseLatchedKeys: true);
            }

            return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
        }

        private void SetRepeatAllowed(bool allowed)
        {
            lock (_stateLock)
            {
                _allowRepeat = allowed;
            }
        }

        private bool TryHandleConversionToggle(int keyCode, bool isKeyDown)
        {
            if (!isKeyDown)
            {
                return false;
            }

            if (!IsCtrlPressed || !IsShiftPressed || IsAltPressed || IsWinPressed)
            {
                return false;
            }

            if (keyCode == (int)Keys.D0)
            {
                SetConversionEnabled(false);
                return true;
            }

            if (keyCode == (int)Keys.D1)
            {
                SetConversionEnabled(true);
                return true;
            }

            return false;
        }

        private void ResetStateInternal(bool releaseLatchedKeys = true)
        {
            lock (_stateLock)
            {
                ResetStateLocked();
            }

            if (releaseLatchedKeys)
            {
                _executor.ReleaseLatchedKeys();
            }
        }

        private void ResetStateLocked()
        {
            _imeOnEngine.Reset();
            _imeOffEngine.Reset();
            _pressedPhysicalKeys.Clear();
            _keyEngineBindings.Clear();
            while (_keyEventQueue.TryDequeue(out _)) { }
            _isRepeating = false;
            _allowRepeat = false;
            _repeatTargetKey = 0;
        }

        private void RemoveQueuedKeyDowns(int keyCode)
        {
            var remaining = new List<KeyEventData>();
            while (_keyEventQueue.TryDequeue(out var item))
            {
                if (!(item.IsKeyDown && item.KeyCode == keyCode))
                {
                    remaining.Add(item);
                }
            }

            foreach (var item in remaining)
            {
                _keyEventQueue.Enqueue(item);
            }
        }

        private bool IsCtrlPressed =>
            _pressedModifiers.Contains((int)Keys.ControlKey)
            || _pressedModifiers.Contains((int)Keys.LControlKey)
            || _pressedModifiers.Contains((int)Keys.RControlKey);

        private bool IsShiftPressed =>
            _pressedModifiers.Contains((int)Keys.ShiftKey)
            || _pressedModifiers.Contains((int)Keys.LShiftKey)
            || _pressedModifiers.Contains((int)Keys.RShiftKey);

        private bool IsAltPressed =>
            _pressedModifiers.Contains((int)Keys.Menu)
            || _pressedModifiers.Contains((int)Keys.LMenu)
            || _pressedModifiers.Contains((int)Keys.RMenu);

        private bool IsWinPressed =>
            _pressedModifiers.Contains((int)Keys.LWin)
            || _pressedModifiers.Contains((int)Keys.RWin);

        private bool IsAnyModifierPressed => _pressedModifiers.Count > 0;

        private static bool IsModifierKey(int keyCode)
        {
            return keyCode == (int)Keys.ControlKey || keyCode == (int)Keys.LControlKey || keyCode == (int)Keys.RControlKey
                || keyCode == (int)Keys.ShiftKey || keyCode == (int)Keys.LShiftKey || keyCode == (int)Keys.RShiftKey
                || keyCode == (int)Keys.Menu || keyCode == (int)Keys.LMenu || keyCode == (int)Keys.RMenu
                || keyCode == (int)Keys.LWin || keyCode == (int)Keys.RWin;
        }

        private bool TryUpdateModifierState(int keyCode, bool isKeyDown, bool isKeyUp)
        {
            if (!IsModifierKey(keyCode))
            {
                return false;
            }

            if (isKeyDown)
            {
                _pressedModifiers.Add(keyCode);
            }
            else if (isKeyUp)
            {
                _pressedModifiers.Remove(keyCode);
            }

            return true;
        }

        private void PruneStaleModifiers()
        {
            if (_pressedModifiers.Count == 0)
            {
                return;
            }

            _pressedModifiers.RemoveWhere(vk => (GetAsyncKeyState(vk) & 0x8000) == 0);
        }

        private void ProcessKeyEventQueue()
        {
            while (_workerRunning)
            {
                _keyEventSignal.WaitOne();

                while (_keyEventQueue.TryDequeue(out var eventData))
                {
                    try
                    {
                        List<NaginataAction> actions;
                        lock (_stateLock)
                        {
                            var engine = eventData.UseImeOnEngine ? _imeOnEngine : _imeOffEngine;
                            if (engine == null)
                            {
                                continue;
                            }

                            if (eventData.IsKeyDown)
                            {
                                actions = engine.HandleKeyDown(eventData.KeyCode);
                            }
                            else if (eventData.IsKeyUp)
                            {
                                actions = engine.HandleKeyUp(eventData.KeyCode);
                            }
                            else
                            {
                                continue;
                            }
                        }

                        Logger.LogVerbose($"[Worker] アクション数: {actions.Count}");
                        _executor.Execute(actions);
                    }
                    catch (Exception ex)
                    {
                        Logger.Log($"[Worker] キー処理エラー: {ex.Message}");
                    }
                }
            }
        }

        private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        private struct KbdLlHookStruct
        {
            public int vkCode;
            public int scanCode;
            public int flags;
            public int time;
            public IntPtr dwExtraInfo;
        }

        private const int WhKeyboardLl = 13;
        private const int WmKeydown = 0x0100;
        private const int WmKeyup = 0x0101;
        private const int WmSyskeydown = 0x0104;
        private const int WmSyskeyup = 0x0105;
        private static readonly IntPtr BenkeiMarker = new IntPtr(0x42454E4B); // "BENK"

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

    }
}
