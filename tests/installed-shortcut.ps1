param([string]$Output = 'work/installed-shortcut', [switch]$OnlyPowerPoint, [switch]$OnlyWord,
    [switch]$DesktopAvailable)
$ErrorActionPreference = 'Stop'
# Interactive smoke test. It activates scratch windows and closes only its own documents.
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type @'
using System;
using System.Runtime.InteropServices;
using System.Text;

public static class ShortcutSmoke {
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hwnd);
    [DllImport("user32.dll")] public static extern void SwitchToThisWindow(IntPtr hwnd, bool altTab);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint process);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd, StringBuilder name, int max);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hwnd, StringBuilder text, int max);
    private delegate bool EnumWindowProc(IntPtr hwnd, IntPtr state);
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowProc visit, IntPtr state);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool GetLastInputInfo(ref LASTINPUT info);
    [DllImport("user32.dll")] private static extern uint SendInput(uint count, INPUT[] inputs, int size);

    [StructLayout(LayoutKind.Sequential)] private struct LASTINPUT { public uint Size, Time; }
    [StructLayout(LayoutKind.Sequential)] private struct INPUT { public uint Type; public INPUTUNION Info; }
    [StructLayout(LayoutKind.Explicit)] private struct INPUTUNION {
        [FieldOffset(0)] public KEYBOARD Keyboard;
        [FieldOffset(0)] private MOUSE Mouse;
    }
    [StructLayout(LayoutKind.Sequential)] private struct KEYBOARD {
        public ushort Key, Scan; public uint Flags, Time; public IntPtr Extra;
    }
    [StructLayout(LayoutKind.Sequential)] private struct MOUSE {
        public int X,Y; public uint Data, Flags, Time; public IntPtr Extra;
    }
    public static uint IdleMilliseconds() {
        var info = new LASTINPUT { Size = 8 };
        return GetLastInputInfo(ref info) ? unchecked((uint)Environment.TickCount - info.Time) : 0;
    }
    public static string ClassOf(IntPtr hwnd) {
        var name = new StringBuilder(64); GetClassName(hwnd, name, name.Capacity); return name.ToString();
    }
    public static string TitleOf(IntPtr hwnd) {
        var text = new StringBuilder(256); GetWindowText(hwnd, text, text.Capacity); return text.ToString();
    }
    public static IntPtr FindWindow(string prefix, string name) {
        IntPtr found = IntPtr.Zero;
        EnumWindows(delegate(IntPtr window, IntPtr state) {
            if (!IsWindowVisible(window) || ClassOf(window)!=name) return true;
            string title = TitleOf(window);
            if (title!=prefix && !title.StartsWith(prefix + " -", StringComparison.OrdinalIgnoreCase) &&
                !title.StartsWith(prefix + " [", StringComparison.OrdinalIgnoreCase)) return true;
            found = window;
            return false;
        }, IntPtr.Zero);
        return found;
    }
    public static uint ProcessOf(IntPtr hwnd) { uint result; GetWindowThreadProcessId(hwnd, out result); return result; }
    public static bool Press(IntPtr target) {
        if (GetForegroundWindow()!=target) return false;
        ushort[] keys = {0xA2,0xA0,0xA4,0x4D,0x4D,0xA4,0xA0,0xA2};
        var inputs=new INPUT[keys.Length];
        for (int i=0;i<inputs.Length;i++) {
            inputs[i].Type=1;
            inputs[i].Info.Keyboard.Key=keys[i];
            inputs[i].Info.Keyboard.Flags=i<4 ? 0u : 2u;
        }
        return SendInput((uint)inputs.Length,inputs,Marshal.SizeOf(typeof(INPUT)))==inputs.Length;
    }
}
'@
$destination = [IO.Path]::GetFullPath($Output)
New-Item -ItemType Directory -Path $destination -Force | Out-Null

function Connect-AddIn($application) {
    $application.COMAddIns.Update()
    $add = $application.COMAddIns.Item('LatexOffice.EquationAddIn')
    if (!$add.Connect) { $add.Connect = $true }
    if (!$add.Connect) { throw 'The installed COM add-in did not connect.' }
}
function Use-Shortcut([IntPtr]$window,[string]$class) {
    if ([ShortcutSmoke]::ClassOf($window) -cne $class) { throw 'Unexpected test window.' }
    if ([ShortcutSmoke]::GetForegroundWindow() -ne $window) { $null = [ShortcutSmoke]::SetForegroundWindow($window) }
    if ([ShortcutSmoke]::GetForegroundWindow() -ne $window) {
        $shell = New-Object -ComObject WScript.Shell
        $null = $shell.AppActivate([ShortcutSmoke]::TitleOf($window))
        Start-Sleep -Milliseconds 120
    }
    if ([ShortcutSmoke]::GetForegroundWindow() -ne $window) {
        [ShortcutSmoke]::SwitchToThisWindow($window,$true)
        Start-Sleep -Milliseconds 120
    }
    if (![ShortcutSmoke]::Press($window)) { throw 'Could not send shortcut to the scratch window.' }
}
function Count-Fractions($archivePath,$part) {
    $archive = [IO.Compression.ZipFile]::OpenRead($archivePath)
    try {
        $reader = [IO.StreamReader]::new($archive.GetEntry($part).Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $xml.SelectNodes('//*[local-name()="oMath"]//*[local-name()="f"]').Count
    } finally { $archive.Dispose() }
}

$until = (Get-Date).AddSeconds(14)
while (!$DesktopAvailable -and [ShortcutSmoke]::IdleMilliseconds() -lt 4000) {
    if ((Get-Date) -ge $until) { throw 'The desktop is active. Run this smoke test when it is idle.' }
    Start-Sleep -Milliseconds 200
}
$previous = [ShortcutSmoke]::GetForegroundWindow()
$report = [Collections.Generic.List[object]]::new()
$latex = 'Prefix $\frac{x_i}{y}$'
$word = $null
$doc = $null
$deck = $null
try {
    if (!$OnlyPowerPoint) {
        $oldWordIds = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
        $word = New-Object -ComObject Word.Application
        Connect-AddIn $word
        $doc = $word.Documents.Add([Type]::Missing,[Type]::Missing,[Type]::Missing,$true)
        $docPath = Join-Path $destination 'hotkey.docx'
        $doc.Content.Text = $latex
        $word.Visible = $true
        $doc.Activate()
        $doc.Range($latex.Length,$latex.Length).Select()
        $window = [IntPtr]$word.ActiveWindow.Hwnd
        $wordPid = [ShortcutSmoke]::ProcessOf($window)
        Use-Shortcut $window OpusApp
        $limit = (Get-Date).AddSeconds(5)
        do { Start-Sleep -Milliseconds 100 } until ($doc.OMaths.Count -eq 1 -or (Get-Date) -ge $limit)
        if ($doc.OMaths.Count -ne 1) { throw 'Word shortcut did not insert an equation.' }
        $doc.SaveAs2($docPath,12)
        $doc.Close(0)
        $doc = $null
        if ((Count-Fractions $docPath 'word/document.xml') -ne 1) { throw 'Word did not save a native fraction.' }
        $report.Add([pscustomobject]@{ host='Word'; connected=$true; caretMode=$true; nativeFraction=$true })
    }
    if (!$OnlyWord) {
        $ppt = New-Object -ComObject PowerPoint.Application
        Connect-AddIn $ppt
        $deck = $ppt.Presentations.Add(-1)
        $slide = $deck.Slides.Add(1,12)
        $textbox = $slide.Shapes.AddTextbox(1,50,50,720,100)
        $r = $textbox.TextFrame.TextRange
        $r.Text = $latex
        $deck.Windows.Item(1).Activate()
        $r.Characters($latex.Length+1,0).Select()
        $selection = $ppt.ActiveWindow.Selection
        if ($selection.Type -ne 3 -or $selection.TextRange.Length -ne 0) { throw 'PowerPoint did not position a text caret.' }
        "PowerPoint selection Start=$($selection.TextRange.Start) Length=$($selection.TextRange.Length)"
        $window = [ShortcutSmoke]::FindWindow($deck.Name, 'PPTFrameClass')
        if ($window -eq [IntPtr]::Zero) { throw "Could not find the scratch PowerPoint window ($($deck.Name))." }
        Use-Shortcut $window PPTFrameClass
        $limit = (Get-Date).AddSeconds(5)
        do { Start-Sleep -Milliseconds 100 } until (!$r.Text.Contains('$') -or (Get-Date) -ge $limit)
        if ($r.Text.Contains('$')) { throw 'PowerPoint shortcut did not insert an equation.' }
        $deckPath = Join-Path $destination 'hotkey.pptx'
        $deck.SaveAs($deckPath,24)
        $deck.Close()
        $deck = $null
        if ((Count-Fractions $deckPath 'ppt/slides/slide1.xml') -ne 1) { throw 'PowerPoint did not save a native fraction.' }
        $report.Add([pscustomobject]@{ host='PowerPoint'; connected=$true; caretMode=$true; nativeFraction=$true })
    }
} finally {
    if ($deck) { $deck.Saved=-1; $deck.Close() }
    if ($doc) { $doc.Close(0) }
    if ($wordPid -and $wordPid -notin $oldWordIds -and $word.Documents.Count -eq 0) { $word.Quit(0) }
    if ($previous -ne [IntPtr]::Zero) { $null=[ShortcutSmoke]::SetForegroundWindow($previous) }
    if ($report.Count) {
        ConvertTo-Json -InputObject $report.ToArray() | Set-Content -LiteralPath (Join-Path $destination 'results.json') -Encoding UTF8
        $report
    }
}
