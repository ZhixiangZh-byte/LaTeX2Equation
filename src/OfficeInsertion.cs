using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;

namespace LatexOffice
{
    public static class OfficeInsertion
    {
        // These methods also allow the regression runner to exercise the production
        // paste path on its own ranges, without selecting a user's Office window.
        public static void Word(object application, object target, string mathml)
        {
            WithClipboardRetry(delegate { PasteWord(application, target, mathml); });
        }

        private static void PasteWord(object application, object target, string mathml)
        {
            dynamic app = application;
            dynamic range = target;
            string original = range.Text;
            if ((int)range.OMaths.Count != 0)
                throw new InvalidOperationException("The target already contains an Office equation.");
            dynamic document = range.Document;
            dynamic undo = app.UndoRecord;
            int start = (int)range.Start;
            int end = (int)range.End;
            bool changed = false;

            using (var clipboard = new EquationClipboard(WordMathML(range, mathml), false))
            {
                undo.StartCustomRecord("Convert LaTeX equation");
                try
                {
                    clipboard.RequireOwnership();
                    range.Paste();
                    if ((int)range.OMaths.Count == 0)
                    {
                        changed = (string)range.Text != original;
                        throw new ClipboardRejectedException(null);
                    }
                }
                catch (Exception error)
                {
                    if (!changed)
                    {
                        try { changed = (int)range.Start != start || (string)range.Text != original; }
                        catch (COMException) {}
                    }
                    undo.EndCustomRecord();
                    if (changed)
                    {
                        document.Undo(1);
                        range.SetRange(start, end);
                        if ((string)range.Text != original)
                            throw new InvalidOperationException("Word could not restore the original text after a paste error. Check the document before retrying.", error);
                    }
                    if (!changed && error is COMException) throw new ClipboardRejectedException(error);
                    throw;
                }
                undo.EndCustomRecord();
            }
        }

        private static string WordMathML(dynamic range, string mathml)
        {
            XElement math = XElement.Parse(mathml, LoadOptions.PreserveWhitespace);
            if ((string)math.Attribute("display") != "block") return mathml;
            dynamic paragraphs = range.Paragraphs;
            dynamic surrounding = range.Duplicate;
            surrounding.SetRange((int)paragraphs.Item(1).Range.Start, (int)range.Start);
            bool inline = !String.IsNullOrWhiteSpace((string)surrounding.Text);
            surrounding.SetRange((int)range.End, (int)paragraphs.Item(paragraphs.Count).Range.End);
            inline = inline || !String.IsNullOrWhiteSpace((string)surrounding.Text);
            if (!inline) return mathml;
            math.Attribute("display").Remove();
            math.SetAttributeValue("displaystyle", "true");
            return math.ToString(SaveOptions.DisableFormatting);
        }

        public static void PowerPoint(object application, object target, string mathml)
        {
            PowerPoint(application, target, mathml, true);
        }

        public static void PowerPoint(object application, object target, string mathml, bool activePresentation)
        {
            WithClipboardRetry(delegate { PastePowerPoint(application, target, mathml, activePresentation); });
        }

        private static void PastePowerPoint(object application, object target, string mathml, bool activePresentation)
        {
            dynamic app = application;
            dynamic range = target;
            string original = range.Text;
            using (var clipboard = new EquationClipboard(mathml, true))
            {
                if (activePresentation) app.StartNewUndoEntry();
                bool changed = false;
                try
                {
                    clipboard.RequireOwnership();
                    dynamic inserted = range.Paste();
                    string result = inserted == null ? null : (string)inserted.Text;
                    changed = (string)range.Text != original || (result != null && result != original);
                    if (!changed) throw new ClipboardRejectedException(null);
                    if (String.IsNullOrWhiteSpace(result) || result.TrimStart().StartsWith("<math", StringComparison.Ordinal) ||
                        result.IndexOf("http://www.w3.org/1998/Math/MathML", StringComparison.Ordinal) >= 0)
                        throw new InvalidOperationException("PowerPoint did not import an editable equation.");
                }
                catch (Exception error)
                {
                    if (!changed)
                    {
                        try { changed = (string)range.Text != original; }
                        catch (COMException) {}
                    }
                    if (changed && activePresentation && (bool)app.CommandBars.GetEnabledMso("Undo"))
                        app.CommandBars.ExecuteMso("Undo");
                    if (!changed && error is COMException) throw new ClipboardRejectedException(error);
                    throw;
                }
            }
        }

        private static void WithClipboardRetry(Action paste)
        {
            for (int attempt = 0; ; attempt++)
            {
                try { paste(); return; }
                catch (ClipboardRejectedException) { if (attempt >= 4) throw; }
                catch (ExternalException error)
                {
                    if (error.ErrorCode != unchecked((int)0x800401D0)) throw;
                    if (attempt >= 4) throw new ClipboardRejectedException(error);
                }
                // Back off only when Office or another app temporarily owns the clipboard.
                System.Threading.Thread.Sleep(20 << attempt);
            }
        }

        private sealed class ClipboardRejectedException : InvalidOperationException
        {
            public ClipboardRejectedException(Exception previous) :
                base("Office could not paste an editable equation. The original LaTeX is still in place.", previous) {}
        }

        private sealed class EquationClipboard : IDisposable
        {
            private readonly System.Runtime.InteropServices.ComTypes.IDataObject original;
            private readonly DataObject data;
            private readonly uint sequence;

            public EquationClipboard(string mathml, bool namedMathML)
            {
                int captured = OleGetClipboard(out original);
                if (captured < 0) Marshal.ThrowExceptionForHR(captured);
                uint before = GetClipboardSequenceNumber();
                data = new DataObject();
                if (namedMathML)
                {
                    byte[] bytes = Encoding.Unicode.GetBytes(mathml + "\0");
                    data.SetData("MathML", false, new MemoryStream(bytes));
                    data.SetData("MathML Presentation", false, new MemoryStream(bytes));
                }
                else data.SetText(mathml, TextDataFormat.UnicodeText);
                data.SetData("CanIncludeInClipboardHistory", false, new MemoryStream(new byte[4]));
                data.SetData("CanUploadToCloudClipboard", false, new MemoryStream(new byte[4]));
                if (before != GetClipboardSequenceNumber())
                    throw new InvalidOperationException("The clipboard changed. Try the shortcut again.");
                Clipboard.SetDataObject(data, false, 2, 15);
                sequence = GetClipboardSequenceNumber();
            }

            public void RequireOwnership()
            {
                if (sequence != GetClipboardSequenceNumber())
                    throw new InvalidOperationException("The clipboard changed. Try the shortcut again.");
            }

            public void Dispose()
            {
                for (int attempt = 0; attempt < 3 && OleIsCurrentClipboard(data) == 0; attempt++)
                {
                    if (OleSetClipboard(original) >= 0) return;
                    System.Threading.Thread.Sleep(10 << attempt);
                }
            }

            [DllImport("ole32.dll")]
            private static extern int OleGetClipboard(out System.Runtime.InteropServices.ComTypes.IDataObject value);

            [DllImport("ole32.dll")]
            private static extern int OleSetClipboard(System.Runtime.InteropServices.ComTypes.IDataObject value);

            [DllImport("ole32.dll")]
            private static extern int OleIsCurrentClipboard(System.Runtime.InteropServices.ComTypes.IDataObject value);

            [DllImport("user32.dll")]
            private static extern uint GetClipboardSequenceNumber();
        }
    }
}
