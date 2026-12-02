# Uses temporary clipboard data and a hidden presentation. Run while the clipboard is idle.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -LiteralPath (Join-Path $root 'dist/LatexOffice.dll')
Add-Type 'using System.Runtime.InteropServices; public class ClipboardSequence { [DllImport("user32.dll")] public static extern uint GetClipboardSequenceNumber(); }'
Add-Type @'
using System;
using System.Threading;
using System.Runtime.InteropServices;
public sealed class ClipboardLockFixture : IDisposable {
    [DllImport("user32.dll")] static extern bool OpenClipboard(IntPtr hwnd);
    [DllImport("user32.dll")] static extern bool CloseClipboard();
    readonly ManualResetEvent ready = new ManualResetEvent(false), done = new ManualResetEvent(false);
    readonly Thread worker;
    bool locked;
    public ClipboardLockFixture() {
        worker = new Thread(delegate() {
            locked = OpenClipboard(IntPtr.Zero);
            ready.Set();
            if (locked) { try { done.WaitOne(3000); } finally { CloseClipboard(); } }
        });
        worker.Start(); ready.WaitOne();
        if (!locked) { Dispose(); throw new InvalidOperationException("Fixture could not acquire clipboard."); }
    }
    public void Dispose() { done.Set(); worker.Join(); ready.Dispose(); done.Dispose(); }
}
'@
$kind = [LatexOffice.Renderer].Assembly.GetType('LatexOffice.ClipboardSnapshot')
$snapshot = [Activator]::CreateInstance($kind,$true)
$restore = $kind.GetMethod('Restore',[Reflection.BindingFlags]'NonPublic,Instance')
$expected = $null
try {
    $source = '测试公式 $B=\langle\mathbf z\mathbf z^{\mathsf T}\rangle$'
    $html = '<span>clipboard regression</span>'
    $data = [Windows.Forms.DataObject]::new()
    $data.SetText($source)
    $data.SetData('HTML Format',$html)
    [Windows.Forms.Clipboard]::SetDataObject($data,$true)
    $expected = [ClipboardSequence]::GetClipboardSequenceNumber()
    $renderer = [LatexOffice.Renderer]::new((Get-Command node.exe).Source,(Join-Path $root 'dist/renderer.cjs'))
    $ppt = New-Object -ComObject PowerPoint.Application
    $deck = $ppt.Presentations.Add(0)
    $slide = $deck.Slides.Add(1,12)
    $range = $slide.Shapes.AddTextbox(1,10,10,600,70).TextFrame.TextRange
    $range.Text = $source
    $f = [LatexOffice.FormulaLocator]::Locate($source,$source.Length,0)
    $math = $renderer.Render($f.Tex,$f.Display)
    $locked = [ClipboardLockFixture]::new()
    try {
        $failed = $false
        try { [LatexOffice.OfficeInsertion]::PowerPoint($ppt,$range.Characters(1+$f.Start,$f.Length),$math.mathml,$false) }
        catch { $failed = $_.Exception.GetBaseException().Message.Contains('占用') }
        if (!$failed -or $range.Text -cne $source) { throw 'Busy clipboard did not preserve the source.' }
    } finally { $locked.Dispose() }
    [LatexOffice.OfficeInsertion]::PowerPoint($ppt,$range.Characters(1+$f.Start,$f.Length),$math.mathml,$false)
    if ([Windows.Forms.Clipboard]::GetText() -cne $source -or
        [Windows.Forms.Clipboard]::GetData('HTML Format') -cne $html) {throw 'Clipboard formats changed.'}
    $expected = [ClipboardSequence]::GetClipboardSequenceNumber()
    $file = Join-Path $root 'work/clipboard-regression.pptx'
    $deck.SaveAs($file,24)
    $copyRange = $slide.Shapes.AddTextbox(1,10,100,600,70).TextFrame.TextRange
    $copyRange.Text = 'copy-after-equation'
    $copyRange.Copy()
    $expected = [ClipboardSequence]::GetClipboardSequenceNumber()
    $dest = $slide.Shapes.AddTextbox(1,10,190,600,70).TextFrame.TextRange
    $null = $dest.Paste()
    if ($dest.Text.Trim() -cne 'copy-after-equation') {throw 'PowerPoint copy/paste failed.'}
    $expected = [ClipboardSequence]::GetClipboardSequenceNumber()
    $deck.Saved=-1
    $deck.Close()
    $deck=$null
    $zip = [IO.Compression.ZipFile]::OpenRead($file)
    try {
        $reader = [IO.StreamReader]::new($zip.GetEntry('ppt/slides/slide1.xml').Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        if (!$xml.SelectSingleNode('//*[local-name()="oMath"]//*[local-name()="sSup"]') -or
            !$xml.DocumentElement.InnerText.Contains('测试公式')) {throw 'Missing native equation or surrounding text.'}
    } finally { $zip.Dispose() }
    'PASS: caret location, native superscript, Chinese prefix, restored Unicode + HTML, subsequent PowerPoint copy/paste.'
} finally {
    if ($null -ne $expected) { $restore.Invoke($snapshot,@([uint32]$expected)) }
    $snapshot.Dispose()
    if ($renderer) { $renderer.Dispose() }
    if ($deck) { $deck.Saved=-1; $deck.Close() }
}
