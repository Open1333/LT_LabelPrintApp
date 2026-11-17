using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace RickyLabelPrintApp
{
    public static class Win32Helper
    {
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc enumProc, IntPtr lParam);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int vKey);
        [DllImport("user32.dll")] public static extern void mouse_event(uint dwFlags, int dx, int dy, uint dwData, int dwExtraInfo);

        public const int SW_RESTORE = 9;
        public const int SW_MAXIMIZE = 3;
        private const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
        private const uint MOUSEEVENTF_LEFTUP = 0x0004;

        [DllImport("user32.dll")] public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);
        [DllImport("user32.dll")] public static extern bool UnregisterHotKey(IntPtr hWnd, int id);

        public const int HOTKEY_ID_STOP_Q = 9001;
        public const uint VK_Q = 0x51;
        public static volatile bool GlobalQTriggered = false;

        public static void ResetQStop()
        {
            GlobalQTriggered = false;
            GetAsyncKeyState(0x51); // flush buffer
        }

        public static bool IsQPressed()
        {
            if (GlobalQTriggered) return true;
            short state = GetAsyncKeyState(0x51); // 'Q' key
            if (((state & 0x8000) != 0) || ((state & 0x0001) != 0))
            {
                GlobalQTriggered = true;
                return true;
            }
            return false;
        }

        public static string GetWindowTitle(IntPtr hWnd)
        {
            var sb = new StringBuilder(512);
            GetWindowText(hWnd, sb, 512);
            return sb.ToString();
        }

        public static List<(IntPtr Handle, string Title)> GetAllVisibleWindows()
        {
            var list = new List<(IntPtr, string)>();
            EnumWindows((hWnd, lParam) =>
            {
                if (IsWindowVisible(hWnd))
                {
                    string title = GetWindowTitle(hWnd);
                    if (!string.IsNullOrWhiteSpace(title))
                        list.Add((hWnd, title));
                }
                return true;
            }, IntPtr.Zero);
            return list;
        }

        public static void ClickAt(int x, int y)
        {
            Cursor.Position = new System.Drawing.Point(x, y);
            Thread.Sleep(30);
            mouse_event(MOUSEEVENTF_LEFTDOWN | MOUSEEVENTF_LEFTUP, x, y, 0, 0);
        }

        public static void SendKeysWait(string keys)
        {
            if (IsQPressed()) return; // Never type into SAP after Q is pressed!
            SendKeys.SendWait(keys);
        }
    }
}

