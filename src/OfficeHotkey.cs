using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace LatexOffice
{
    internal sealed class OfficeHotkey : IDisposable
    {
        private const int WhGetMessage = 3, WmKeyDown = 0x100, WmSysKeyDown = 0x104;
        private const int KeyM = 0x4D, Shift = 0x10, ControlKey = 0x11, Alt = 0x12, RightAlt = 0xA5;
        private readonly HookProc procedure;
        private readonly Control dispatcher = new Control();
        private readonly Action action;
        private readonly string hostWindowClass;
        private IntPtr hook;

        public OfficeHotkey(Action action, bool isWord)
        {
            this.action = action;
            hostWindowClass = isWord ? "OpusApp" : "PPTFrameClass";
            procedure = Filter;
            var handle = dispatcher.Handle; // Create the dispatcher on the Office UI thread.
            hook = SetWindowsHookEx(WhGetMessage, procedure, IntPtr.Zero, GetCurrentThreadId());
            if (hook == IntPtr.Zero)
            {
                dispatcher.Dispose();
                throw new Win32Exception(Marshal.GetLastWin32Error());
            }
        }

        private IntPtr Filter(int code, IntPtr take, IntPtr address)
        {
            try
            {
                if (code >= 0 && take.ToInt64() == 1)
                {
                    var message = (NativeMessage)Marshal.PtrToStructure(address, typeof(NativeMessage));
                    if ((message.Message == WmKeyDown || message.Message == WmSysKeyDown) &&
                        message.Key.ToInt64() == KeyM && Down(Shift) && Down(ControlKey) && Down(Alt) &&
                        !Down(RightAlt) && OwnHostWindow(message.Window))
                    {
                        Marshal.WriteInt32(address, IntPtr.Size, 0); // Replace this key message with WM_NULL.
                        if ((message.Flags.ToInt64() & (1L << 30)) == 0)
                            dispatcher.BeginInvoke((MethodInvoker)delegate
                            {
                                if (OwnHostWindow(message.Window)) action();
                            });
                    }
                }
            }
            catch (InvalidOperationException) {}
            return CallNextHookEx(hook, code, take, address);
        }

        private bool OwnHostWindow(IntPtr messageWindow)
        {
            IntPtr root = GetAncestor(messageWindow, 2); // GA_ROOT, excludes owned dialogs.
            if (root == IntPtr.Zero || root != GetForegroundWindow()) return false;
            var name = new StringBuilder(64);
            GetClassName(root, name, name.Capacity);
            return String.Equals(name.ToString(), hostWindowClass, StringComparison.Ordinal);
        }

        private static bool Down(int key) { return GetKeyState(key) < 0; }

        public void Dispose()
        {
            if (hook != IntPtr.Zero) { UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
            dispatcher.Dispose();
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeMessage
        {
            public IntPtr Window;
            public uint Message;
            public IntPtr Key, Flags;
            public uint Time;
            public int X, Y;
        }
        private delegate IntPtr HookProc(int code, IntPtr take, IntPtr message);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int type, HookProc callback, IntPtr module, uint threadId);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr handle);
        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr take, IntPtr message);
        [DllImport("user32.dll")] private static extern short GetKeyState(int key);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr window, uint flag);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder name, int length);
    }
}
