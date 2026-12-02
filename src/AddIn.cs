using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("LaTeX2Equation for Word and PowerPoint")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: ComVisible(false)]

namespace LatexOffice
{
    [ComImport, ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IOfficeLifecycle
    {
        // Office owns the input-only SAFEARRAY. The runtime must never marshal it back.
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application,
            [In] int mode, [In, MarshalAs(UnmanagedType.IDispatch)] object instance,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int mode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true), Guid("D2BEC994-9FBA-4F85-886C-F8EAA75CA5F1"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonActions
    {
        [DispId(101)] void ConvertLatex([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("F5D38191-E7FE-4E9F-9638-7B94AA836D28"), ProgId("LatexOffice.EquationAddIn"),
        ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonActions))]
    public sealed class AddIn : IOfficeLifecycle, IRibbonExtensibility, IRibbonActions
    {
        private object office;
        private bool word, converting;
        private OfficeHotkey hotkey;
        private Renderer renderer;

        public void OnConnection(object application, int mode, object instance, ref Array custom)
        {
            office = application;
            word = ProcessIsWord();
            // Only install the message hook after the host has initialized its UI.
            if (mode != 1) StartHotkey();
        }

        private static bool ProcessIsWord()
        {
            using (var process = System.Diagnostics.Process.GetCurrentProcess())
                return String.Equals(process.ProcessName, "WINWORD", StringComparison.OrdinalIgnoreCase);
        }

        public void OnStartupComplete(ref Array custom) { StartHotkey(); }
        public void OnAddInsUpdate(ref Array custom) {}
        public void OnDisconnection(int mode, ref Array custom) { Stop(); office = null; }
        public void OnBeginShutdown(ref Array custom) { Stop(); }

        private void StartHotkey()
        {
            if (hotkey != null) return;
            try { hotkey = new OfficeHotkey(ConvertActive, word); }
            catch (System.ComponentModel.Win32Exception) { /* Ribbon remains available. */ }
        }

        private void Stop()
        {
            if (hotkey != null) { hotkey.Dispose(); hotkey = null; }
            if (renderer != null) { renderer.Dispose(); renderer = null; }
        }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon><tabs><tab id=""LatexOfficeTab"" label=""LaTeX2Equation"">
    <group id=""LatexOfficeGroup"" label=""Office 公式"">
      <button id=""LatexOfficeConvert"" label=""转换 LaTeX"" size=""large"" imageMso=""EquationInsertNew""
        screentip=""转换光标旁或选中的 LaTeX (Ctrl+Alt+Shift+M)"" onAction=""ConvertLatex""/>
    </group>
  </tab></tabs></ribbon>
</customUI>";
        }

        public void ConvertLatex(object control) { ConvertActive(); }

        private void ConvertActive()
        {
            if (converting || office == null) return;
            converting = true;
            try
            {
                var selection = word ? OfficeSelection.InWord(office) : OfficeSelection.InPowerPoint(office);
                if (renderer == null)
                {
                    string node = (string) Registry.GetValue(@"HKEY_CURRENT_USER\Software\LatexOffice\EquationAddIn", "NodePath", "");
                    string root = Path.GetDirectoryName(typeof(AddIn).Assembly.Location);
                    renderer = new Renderer(node, Path.Combine(root, "renderer.cjs"));
                }
                RenderResult result = renderer.Render(selection.Formula.Tex, selection.Formula.Display);
                if (result.error != null) throw new InvalidOperationException(result.error);
                if (word) OfficeInsertion.Word(office, selection.Target, result.mathml);
                else OfficeInsertion.PowerPoint(office, selection.Target, result.mathml);
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "LaTeX2Equation", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally { converting = false; }
        }
    }
}
