using System;
using System.Runtime.InteropServices;

namespace Benkei
{
    internal static class ImeUtility
    {
        // 0: 未確定(未選択), 1: IsJapaneseInputActiveLegacyMicrosoftIME, 2: IsJapaneseInputActiveCurrentMicrosoftIME
        // いったん true を返した方式を優先して以後の判定コストを下げる。
        private static int _preferredJapaneseInputActiveChecker;

        private const int WmImeControl = 0x0283;
        private const int ImcGetopenstatus = 0x0005;

        // WM_IME_CONTROL で合成文字列の長さを取得（IMM 系 IME 向け）
        private const int ImcGetcompositionstring = 0x0001;

        private const int ImmGetconversionmode = 0x0001;
        private const int ImeCmodeNative = 0x0001;
        private const int GcsCompstr = 0x0008;

        // 旧 Microsoft IME だと GCS_COMPSTR が 0 のことがあるため併用
        private const int GcsCompreadstr = 0x0001;

        // フックコールバック内でのハング防止用タイムアウト (ms)
        private const uint ImeSendMessageTimeoutMs = 50;
        private const uint SmtoAbortIfHung = 0x0002;
        private const uint SmtoBlock = 0x0001;

        public static bool IsJapaneseInputActive()
        {
            if (!TryGetTargetWindow(out var targetWindow))
            {
                return false;
            }

            if (!IsJapaneseKeyboardLayout(targetWindow))
            {
                return false;
            }

            // 最初に true になった方を記憶し、基本はそちらを先に試す。
            // 優先方式が false の場合はもう片方も試して、環境差やアプリ切替に追従する。
            var preferred = System.Threading.Volatile.Read(ref _preferredJapaneseInputActiveChecker);
            if (preferred == 1)
            {
                if (IsJapaneseInputActiveLegacyMicrosoftIME(targetWindow))
                {
                    return true;
                }
                if (IsJapaneseInputActiveCurrentMicrosoftIME(targetWindow))
                {
                    System.Threading.Volatile.Write(ref _preferredJapaneseInputActiveChecker, 2);
                    Logger.LogVerbose("[Interceptor] 日本語入力判定: チェッカーを CurrentMicrosoftIME へ切替");
                    return true;
                }
                return false;
            }

            if (preferred == 2)
            {
                if (IsJapaneseInputActiveCurrentMicrosoftIME(targetWindow))
                {
                    return true;
                }
                if (IsJapaneseInputActiveLegacyMicrosoftIME(targetWindow))
                {
                    System.Threading.Volatile.Write(ref _preferredJapaneseInputActiveChecker, 1);
                    Logger.LogVerbose("[Interceptor] 日本語入力判定: チェッカーを LegacyMicrosoftIME へ切替");
                    return true;
                }
                return false;
            }

            // 未選択: 1 → 2 の順で試して、最初に true になった方を記憶する
            if (IsJapaneseInputActiveLegacyMicrosoftIME(targetWindow))
            {
                System.Threading.Volatile.Write(ref _preferredJapaneseInputActiveChecker, 1);
                Logger.LogVerbose("[Interceptor] 日本語入力判定: チェッカーを LegacyMicrosoftIME に設定");
                return true;
            }

            if (IsJapaneseInputActiveCurrentMicrosoftIME(targetWindow))
            {
                System.Threading.Volatile.Write(ref _preferredJapaneseInputActiveChecker, 2);
                Logger.LogVerbose("[Interceptor] 日本語入力判定: チェッカーを CurrentMicrosoftIME に設定");
                return true;
            }

            return false;
        }

        private static bool IsJapaneseKeyboardLayout(IntPtr hwnd)
        {
            var threadId = GetWindowThreadProcessId(hwnd, out _);
            var layout = GetKeyboardLayout(threadId);
            var languageId = layout.ToInt64() & 0xFFFF;
            if (languageId != 0x0411)
            {
                Logger.LogVerbose("[Interceptor] 日本語入力以外のキーボードレイアウトがアクティブ");
                return false;
            }

            return true;
        }

        public static bool IsJapaneseInputActiveCurrentMicrosoftIME()
        {
            return TryGetTargetWindow(out var target)
                && IsJapaneseKeyboardLayout(target)
                && IsJapaneseInputActiveCurrentMicrosoftIME(target);
        }

        private static bool IsJapaneseInputActiveCurrentMicrosoftIME(IntPtr targetWindow)
        {
            var defaultContext = ImmGetDefaultIMEWnd(targetWindow);
            if (defaultContext == IntPtr.Zero)
            {
                Logger.LogVerbose("[Interceptor] デフォルトIMEウィンドウの取得に失敗");
                return false;
            }

            if (!TrySendImeControl(defaultContext, ImcGetopenstatus, IntPtr.Zero, out var result))
            {
                return false;
            }

            var isOpen = result.ToInt32() != 0;
            if (!isOpen)
            {
                Logger.LogVerbose("[Interceptor] IME==オフ");
                return false;
            }

            if (!TrySendImeControl(defaultContext, ImmGetconversionmode, IntPtr.Zero, out var conversionResult))
            {
                return false;
            }

            var conversion = conversionResult.ToInt32();
            var isNativeMode = (conversion & ImeCmodeNative) != 0;
            Logger.LogVerbose($"[Interceptor] IME変換モード: 0x{conversion:X}, ネイティブ: {isNativeMode}");
            return isNativeMode;
        }

        public static bool IsJapaneseInputActiveLegacyMicrosoftIME()
        {
            return TryGetTargetWindow(out var target)
                && IsJapaneseKeyboardLayout(target)
                && IsJapaneseInputActiveLegacyMicrosoftIME(target);
        }

        private static bool IsJapaneseInputActiveLegacyMicrosoftIME(IntPtr targetWindow)
        {
            var context = ImmGetContext(targetWindow);
            if (context == IntPtr.Zero)
            {
                Logger.LogVerbose("[Interceptor] IMEコンテキストの取得に失敗");
                return false;
            }

            try
            {
                if (!ImmGetOpenStatus(context))
                {
                    Logger.LogVerbose("[Interceptor] IMEがオープンではありません");
                    return false;
                }

                if (ImmGetConversionStatus(context, out var conversion, out _))
                {
                    Logger.LogVerbose("[Interceptor] IMEの変換モードを確認");
                    return (conversion & ImeCmodeNative) != 0;
                }

                return false;
            }
            finally
            {
                ImmReleaseContext(targetWindow, context);
            }
        }

        // 未変換文字が存在するかどうかを取得します。
        public static bool TryHasUnconvertedText()
        {
            var preferred = System.Threading.Volatile.Read(ref _preferredJapaneseInputActiveChecker);
            if (preferred == 1)
            {
                return TryHasUnconvertedTextLegacyMicrosoftIme() || TryHasUnconvertedTextCurrentMicrosoftIME();
            }
            if (preferred == 2)
            {
                return TryHasUnconvertedTextCurrentMicrosoftIME() || TryHasUnconvertedTextLegacyMicrosoftIme();
            }

            if (TryHasUnconvertedTextLegacyMicrosoftIme())
            {
                System.Threading.Volatile.Write(ref _preferredJapaneseInputActiveChecker, 1);
                return true;
            }
            if (TryHasUnconvertedTextCurrentMicrosoftIME())
            {
                System.Threading.Volatile.Write(ref _preferredJapaneseInputActiveChecker, 2);
                return true;
            }

            return false;
        }

        public static bool TryHasUnconvertedTextCurrentMicrosoftIME()
        {
            if (!TryGetTargetWindow(out var focused))
            {
                return false;
            }

            var inputContext = ImmGetContext(focused);
            if (inputContext == IntPtr.Zero)
            {
                return false;
            }

            try
            {
                var bytesNeeded = ImmGetCompositionString(inputContext, GcsCompstr, null, 0);
                if (bytesNeeded < 0) // エラー
                {
                    return false;
                }

                return bytesNeeded > 0;
            }
            finally
            {
                ImmReleaseContext(focused, inputContext);
            }
        }

        /// <summary>
        /// 旧「Microsoft IME (以前のバージョン)」向け: 未確定(未変換)の合成文字が存在するか。
        /// WM_IME_CONTROL(IMC_GETCOMPOSITIONSTRING) 経由で長さを取得します。
        /// </summary>
        public static bool TryHasUnconvertedTextLegacyMicrosoftIme()
        {
            if (!TryGetTargetWindow(out var focused))
            {
                return false;
            }

            var imeWnd = ImmGetDefaultIMEWnd(focused);
            if (imeWnd == IntPtr.Zero)
            {
                return false;
            }

            // 旧 IME は COMPSTR が取れないケースがあるため COMPREADSTR も確認
            if (TrySendImeControl(imeWnd, ImcGetcompositionstring, (IntPtr)GcsCompstr, out var len1) && len1.ToInt32() > 0)
            {
                return true;
            }

            return TrySendImeControl(imeWnd, ImcGetcompositionstring, (IntPtr)GcsCompreadstr, out var len2) && len2.ToInt32() > 0;
        }

        private static bool TrySendImeControl(IntPtr imeWnd, int command, IntPtr lParam, out IntPtr result)
        {
            var sent = SendMessageTimeout(
                imeWnd,
                WmImeControl,
                (IntPtr)command,
                lParam,
                SmtoAbortIfHung | SmtoBlock,
                ImeSendMessageTimeoutMs,
                out result);
            return sent != IntPtr.Zero;
        }

        private static bool TryGetTargetWindow(out IntPtr target)
        {
            if (TryGetFocusedWindow(out target))
            {
                return true;
            }

            target = GetForegroundWindow();
            return target != IntPtr.Zero;
        }

        private static bool TryGetFocusedWindow(out IntPtr focused)
        {
            focused = IntPtr.Zero;

            var foreground = GetForegroundWindow();
            if (foreground == IntPtr.Zero)
            {
                return false;
            }

            var threadId = GetWindowThreadProcessId(foreground, out _);
            if (threadId == 0)
            {
                return false;
            }

            var info = new GuiThreadInfo
            {
                cbSize = (uint)Marshal.SizeOf<GuiThreadInfo>()
            };

            if (!GetGUIThreadInfo(threadId, ref info))
            {
                return false;
            }

            focused = info.hwndFocus != IntPtr.Zero ? info.hwndFocus : info.hwndActive;
            return focused != IntPtr.Zero;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct GuiThreadInfo
        {
            public uint cbSize;
            public uint flags;
            public IntPtr hwndActive;
            public IntPtr hwndFocus;
            public IntPtr hwndCapture;
            public IntPtr hwndMenuOwner;
            public IntPtr hwndMoveSize;
            public IntPtr hwndCaret;
            public RECT rcCaret;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int left;
            public int top;
            public int right;
            public int bottom;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll")]
        private static extern IntPtr GetKeyboardLayout(uint idThread);

        [DllImport("user32.dll")]
        private static extern bool GetGUIThreadInfo(uint idThread, ref GuiThreadInfo lpgui);

        [DllImport("imm32.dll")]
        private static extern IntPtr ImmGetDefaultIMEWnd(IntPtr hWnd);

        [DllImport("imm32.dll")]
        private static extern IntPtr ImmGetContext(IntPtr hWnd);

        [DllImport("imm32.dll")]
        private static extern bool ImmReleaseContext(IntPtr hWnd, IntPtr hIMC);

        [DllImport("imm32.dll", CharSet = CharSet.Unicode)]
        private static extern int ImmGetCompositionString(IntPtr hIMC, int dwIndex, byte[] lpBuf, int dwBufLen);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr SendMessageTimeout(
            IntPtr hWnd,
            int msg,
            IntPtr wParam,
            IntPtr lParam,
            uint fuFlags,
            uint uTimeout,
            out IntPtr lpdwResult);

        [DllImport("imm32.dll")]
        private static extern bool ImmGetOpenStatus(IntPtr hIMC);

        [DllImport("imm32.dll")]
        private static extern bool ImmGetConversionStatus(IntPtr hIMC, out int conversion, out int sentence);
    }
}
