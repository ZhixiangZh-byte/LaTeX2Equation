using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace LatexOffice
{
    // Windows clipboard formats carry native handles. Duplicate them before
    // replacing the clipboard: an IDataObject forwarding to the clipboard is
    // not an independent backup once the owner changes.
    internal sealed class ClipboardSnapshot : IDisposable
    {
        private sealed class Entry { public uint Format; public IntPtr Handle; }
        private readonly List<Entry> entries = new List<Entry>();
        private readonly NativeWindow owner = new NativeWindow();
        internal uint Sequence { get; private set; }
        internal ClipboardSnapshot()
        {
            owner.CreateHandle(new CreateParams { Parent = new IntPtr(-3) });
            try
            {
                Open();
                try
                {
                    uint format = 0;
                    while ((format = EnumClipboardFormats(format)) != 0)
                    {
                        var name = new StringBuilder(256);
                        GetClipboardFormatName(format, name, name.Capacity);
                        // OLE regenerates these owner-specific handles. They are not user content.
                        if (name.ToString() == "Ole Private Data" || name.ToString() == "DataObject" ||
                            name.ToString() == "Ole Source Window") continue;
                        if ((format >= 0x200 && format < 0x400) || format == 0x80)
                            throw new InvalidOperationException("剪贴板包含无法安全备份的专用格式。请重新复制公式文本后再转换。");
                        IntPtr source = GetClipboardData(format);
                        if (source == IntPtr.Zero) throw new InvalidOperationException("无法读取剪贴板中的一种格式，原内容已保留。请重新复制公式文本。");
                        ushort type = (ushort)(format == 0x82 ? 2 : format == 0x83 ? 3 : format);
                        IntPtr copy = (format == 14 || format == 0x8E) ? CopyEnhMetaFile(source, null) :
                            OleDuplicateData(source, type, 0);
                        if (copy == IntPtr.Zero) throw new InvalidOperationException("无法备份剪贴板内容。请重新复制公式文本。");
                        entries.Add(new Entry { Format = format, Handle = copy });
                    }
                    Sequence = GetClipboardSequenceNumber();
                }
                finally { CloseClipboard(); }
            }
            catch { Dispose(); throw; }
        }

        internal void Restore(uint expected)
        {
            Open();
            try
            {
                if (GetClipboardSequenceNumber() != expected) return;
                if (!EmptyClipboard()) throw new InvalidOperationException("无法恢复剪贴板。");
                foreach (Entry item in entries)
                {
                    if (SetClipboardData(item.Format, item.Handle) == IntPtr.Zero)
                        throw new InvalidOperationException("Windows 未能恢复一种剪贴板格式。请重新复制原内容。");
                    item.Handle = IntPtr.Zero; // Windows now owns this handle.
                }
            }
            finally { CloseClipboard(); }
        }

        private void Open()
        {
            for (int i = 0; i < 16; i++)
            {
                if (OpenClipboard(owner.Handle)) return;
                Thread.Sleep(15);
            }
            throw new InvalidOperationException("系统剪贴板正被占用，请稍后再试。");
        }

        public void Dispose()
        {
            foreach (Entry item in entries)
            {
                if (item.Handle == IntPtr.Zero) continue;
                if (item.Format == 2 || item.Format == 9 || item.Format == 0x82) DeleteObject(item.Handle);
                else if (item.Format == 14 || item.Format == 0x8E) DeleteEnhMetaFile(item.Handle);
                else
                {
                    if (item.Format == 3 || item.Format == 0x83)
                    {
                        IntPtr header = GlobalLock(item.Handle);
                        if (header != IntPtr.Zero)
                        {
                            DeleteMetaFile(Marshal.ReadIntPtr(header, IntPtr.Size == 8 ? 16 : 12));
                            GlobalUnlock(item.Handle);
                        }
                    }
                    GlobalFree(item.Handle);
                }
            }
            entries.Clear();
            owner.DestroyHandle();
        }
        [DllImport("ole32.dll")] private static extern IntPtr OleDuplicateData(IntPtr handle, ushort format, uint flags);
        [DllImport("user32.dll")] internal static extern uint GetClipboardSequenceNumber();
        [DllImport("user32.dll")] private static extern bool OpenClipboard(IntPtr window);
        [DllImport("user32.dll")] private static extern bool CloseClipboard();
        [DllImport("user32.dll")] private static extern bool EmptyClipboard();
        [DllImport("user32.dll")] private static extern uint EnumClipboardFormats(uint previous);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetClipboardFormatName(uint f, StringBuilder name, int capacity);
        [DllImport("user32.dll")] private static extern IntPtr GetClipboardData(uint f);
        [DllImport("user32.dll")] private static extern IntPtr SetClipboardData(uint f, IntPtr data);
        [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr handle);
        [DllImport("gdi32.dll")] private static extern bool DeleteEnhMetaFile(IntPtr handle);
        [DllImport("gdi32.dll", CharSet=CharSet.Unicode)] private static extern IntPtr CopyEnhMetaFile(IntPtr handle, string file);
        [DllImport("gdi32.dll")] private static extern bool DeleteMetaFile(IntPtr handle);
        [DllImport("kernel32.dll")] private static extern IntPtr GlobalLock(IntPtr handle);
        [DllImport("kernel32.dll")] private static extern bool GlobalUnlock(IntPtr handle);
        [DllImport("kernel32.dll")] private static extern IntPtr GlobalFree(IntPtr handle);
    }
}
