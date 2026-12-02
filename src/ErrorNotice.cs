using System;
using System.Drawing;
using System.Windows.Forms;

namespace LatexOffice
{
    internal sealed class ErrorNotice : Form
    {
        private readonly Timer lifetime = new Timer { Interval = 6000 };
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams
        {
            get { var options = base.CreateParams; options.ExStyle |= 0x08000080; return options; }
        }
        internal static void Display(string message)
        {
            var notice = new ErrorNotice { Text = "LaTeX2Equation", ShowInTaskbar = false,
                FormBorderStyle = FormBorderStyle.FixedToolWindow, StartPosition = FormStartPosition.Manual,
                ClientSize = new Size(390, 100), TopMost = true };
            notice.Controls.Add(new Label { Dock = DockStyle.Fill, Text = message, Padding = new Padding(12) });
            var area = Screen.FromPoint(Cursor.Position).WorkingArea;
            notice.Location = new Point(area.Right - notice.Width - 12, area.Bottom - notice.Height - 12);
            notice.lifetime.Tick += delegate { notice.Close(); };
            notice.FormClosed += delegate { notice.lifetime.Dispose(); };
            notice.Show();
            notice.lifetime.Start();
        }
    }
}
