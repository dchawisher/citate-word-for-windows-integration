param(
    [Parameter(Mandatory = $true)]
    [string] $DllPath,
    [switch] $TemplateOnly
)

$ErrorActionPreference = "Stop"

function Assert-Equal {
    param(
        [Parameter(Mandatory = $true)] $Actual,
        [Parameter(Mandatory = $true)] $Expected,
        [Parameter(Mandatory = $true)] [string] $Message
    )

    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')"
    }
}

$testDirectory = Join-Path $env:TEMP ("citate-inline-macro-test-" + [Guid]::NewGuid().ToString("N"))
$nativeDocument = [IntPtr]::Zero
$word = $null
$wordProcess = $null
$document = $null
$tokenPointer = [IntPtr]::Zero
$tokenArray = [IntPtr]::Zero
$fieldList = [IntPtr]::Zero
$copyDataReceiver = $null

try {
    Write-Host "Preparing native connector..."
    New-Item -ItemType Directory -Path $testDirectory | Out-Null
    $localDllPath = [IO.Path]::GetFullPath($DllPath)
    $localTemplatePath = Join-Path $testDirectory "Citate.dotm"
    $templatePath = Join-Path (Split-Path -Parent $DllPath) "Citate.dotm"
    Copy-Item -LiteralPath $templatePath -Destination $localTemplatePath

    $escapedDllPath = $localDllPath.Replace('"', '""')
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public static class CitateWordIntegrationNative
{
    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        CharSet = CharSet.Unicode, EntryPoint = "getDocument")]
    public static extern ushort GetDocument(string documentName, out IntPtr document);

    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        CharSet = CharSet.Unicode, EntryPoint = "convertTokensToFields")]
    public static extern ushort ConvertTokensToFields(IntPtr document, IntPtr tokens,
        uint tokenCount, ushort noteType, string fieldType, out IntPtr fields);

    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        EntryPoint = "cleanup")]
    public static extern ushort Cleanup(IntPtr document);

    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        EntryPoint = "complete")]
    public static extern ushort Complete(IntPtr document);

    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        EntryPoint = "freeDocument")]
    public static extern void FreeDocument(IntPtr document);

    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        EntryPoint = "freeData")]
    public static extern void FreeData(IntPtr data);

    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        EntryPoint = "getError")]
    public static extern IntPtr GetError();

    [DllImport(@"$escapedDllPath", CallingConvention = CallingConvention.StdCall,
        EntryPoint = "clearError")]
    public static extern void ClearError();
}

public sealed class CitateCopyDataReceiver : IDisposable
{
    private const uint WM_COPYDATA = 0x004A;
    private const uint WM_CLOSE = 0x0010;
    private const uint WM_DESTROY = 0x0002;
    private const int ERROR_CLASS_ALREADY_EXISTS = 1410;
    private const string AnchorWindowClassName = "MozillaWindowClass";
    private const string WindowClassName = "Mozilla_citate_test_RemoteWindow";

    [UnmanagedFunctionPointer(CallingConvention.Winapi)]
    private delegate IntPtr WindowProcedure(IntPtr window, uint message,
        UIntPtr wParam, IntPtr lParam);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct WindowClass
    {
        public uint size;
        public uint style;
        public WindowProcedure windowProcedure;
        public int classExtra;
        public int windowExtra;
        public IntPtr instance;
        public IntPtr icon;
        public IntPtr cursor;
        public IntPtr background;
        [MarshalAs(UnmanagedType.LPWStr)] public string menuName;
        [MarshalAs(UnmanagedType.LPWStr)] public string className;
        public IntPtr smallIcon;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Point
    {
        public int x;
        public int y;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Message
    {
        public IntPtr window;
        public uint message;
        public UIntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public Point point;
        public uint privateData;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct CopyData
    {
        public IntPtr dataType;
        public int byteCount;
        public IntPtr data;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr GetModuleHandle(string moduleName);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern ushort RegisterClassEx(ref WindowClass windowClass);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateWindowEx(uint extendedStyle, string className,
        string windowName, uint style, int x, int y, int width, int height,
        IntPtr parent, IntPtr menu, IntPtr instance, IntPtr parameter);

    [DllImport("user32.dll", CharSet = CharSet.Ansi)]
    private static extern IntPtr FindWindow(string className, string windowName);

    [DllImport("user32.dll")]
    private static extern IntPtr DefWindowProc(IntPtr window, uint message,
        UIntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern int GetMessage(out Message message, IntPtr window,
        uint minimumMessage, uint maximumMessage);

    [DllImport("user32.dll")]
    private static extern bool TranslateMessage(ref Message message);

    [DllImport("user32.dll")]
    private static extern IntPtr DispatchMessage(ref Message message);

    [DllImport("user32.dll")]
    private static extern bool DestroyWindow(IntPtr window);

    [DllImport("user32.dll")]
    private static extern void PostQuitMessage(int exitCode);

    [DllImport("user32.dll")]
    private static extern bool PostMessage(IntPtr window, uint message,
        UIntPtr wParam, IntPtr lParam);

    private readonly AutoResetEvent ready = new AutoResetEvent(false);
    private readonly AutoResetEvent messageReceived = new AutoResetEvent(false);
    private readonly Thread windowThread;
    private readonly WindowProcedure windowProcedure;
    private IntPtr anchorWindow;
    private IntPtr window;
    private Exception startupError;
    private string lastPayload;
    private long lastDataType;
    private bool disposed;

    public CitateCopyDataReceiver()
    {
        windowProcedure = HandleWindowMessage;
        windowThread = new Thread(RunMessageWindow);
        windowThread.IsBackground = true;
        windowThread.Start();
        if (!ready.WaitOne(TimeSpan.FromSeconds(5)))
        {
            throw new TimeoutException("The WM_COPYDATA test window did not start");
        }
        if (startupError != null)
        {
            throw new InvalidOperationException("Could not start the WM_COPYDATA test window",
                startupError);
        }
    }

    public string WaitForPayload(int timeoutMilliseconds)
    {
        if (!messageReceived.WaitOne(timeoutMilliseconds))
        {
            throw new TimeoutException("Word did not send a WM_COPYDATA integration command");
        }
        return lastPayload;
    }

    public long LastDataType
    {
        get { return lastDataType; }
    }

    public bool OwnsCitateLookup
    {
        get
        {
            return FindWindow("ZoteroMessageWindow", null) == IntPtr.Zero
                && FindWindow(AnchorWindowClassName, null) == anchorWindow;
        }
    }

    public void Dispose()
    {
        if (disposed)
        {
            return;
        }
        disposed = true;
        if (anchorWindow != IntPtr.Zero)
        {
            PostMessage(anchorWindow, WM_CLOSE, UIntPtr.Zero, IntPtr.Zero);
        }
        if (window != IntPtr.Zero)
        {
            PostMessage(window, WM_CLOSE, UIntPtr.Zero, IntPtr.Zero);
            windowThread.Join(TimeSpan.FromSeconds(5));
        }
        ready.Dispose();
        messageReceived.Dispose();
    }

    private void RunMessageWindow()
    {
        try
        {
            IntPtr instance = GetModuleHandle(null);
            RegisterWindowClass(AnchorWindowClassName, instance);
            RegisterWindowClass(WindowClassName, instance);
            anchorWindow = CreateWindowEx(0, AnchorWindowClassName,
                "Citate integration test anchor", 0, 0, 0, 0, 0,
                IntPtr.Zero, IntPtr.Zero, instance, IntPtr.Zero);
            if (anchorWindow == IntPtr.Zero)
            {
                throw new InvalidOperationException("Could not create the Mozilla anchor window: "
                    + Marshal.GetLastWin32Error());
            }
            window = CreateWindowEx(0, WindowClassName, "Citate integration test", 0,
                0, 0, 0, 0, IntPtr.Zero, IntPtr.Zero, instance, IntPtr.Zero);
            if (window == IntPtr.Zero)
            {
                throw new InvalidOperationException("Could not create the Citate remote window: "
                    + Marshal.GetLastWin32Error());
            }
        }
        catch (Exception error)
        {
            startupError = error;
        }
        finally
        {
            ready.Set();
        }

        if (window == IntPtr.Zero)
        {
            return;
        }
        Message message;
        while (GetMessage(out message, IntPtr.Zero, 0, 0) > 0)
        {
            TranslateMessage(ref message);
            DispatchMessage(ref message);
        }
    }

    private void RegisterWindowClass(string className, IntPtr instance)
    {
        WindowClass windowClass = new WindowClass();
        windowClass.size = (uint)Marshal.SizeOf(typeof(WindowClass));
        windowClass.windowProcedure = windowProcedure;
        windowClass.instance = instance;
        windowClass.className = className;
        ushort atom = RegisterClassEx(ref windowClass);
        int error = Marshal.GetLastWin32Error();
        if (atom == 0 && error != ERROR_CLASS_ALREADY_EXISTS)
        {
            throw new InvalidOperationException("RegisterClassEx failed with error " + error);
        }
    }

    private IntPtr HandleWindowMessage(IntPtr messageWindow, uint message,
        UIntPtr wParam, IntPtr lParam)
    {
        if (message == WM_COPYDATA)
        {
            CopyData copyData = (CopyData)Marshal.PtrToStructure(lParam, typeof(CopyData));
            if (copyData.byteCount < 0 || copyData.byteCount > 1024 * 1024)
            {
                return IntPtr.Zero;
            }
            byte[] bytes = new byte[copyData.byteCount];
            if (bytes.Length > 0)
            {
                Marshal.Copy(copyData.data, bytes, 0, bytes.Length);
            }
            lastDataType = copyData.dataType.ToInt64();
            Encoding encoding = lastDataType == 2 ? Encoding.Unicode : Encoding.UTF8;
            lastPayload = encoding.GetString(bytes).TrimEnd('\0');
            messageReceived.Set();
            return new IntPtr(1);
        }
        if (message == WM_CLOSE)
        {
            DestroyWindow(messageWindow);
            return IntPtr.Zero;
        }
        if (message == WM_DESTROY)
        {
            if (messageWindow == anchorWindow)
            {
                anchorWindow = IntPtr.Zero;
            }
            if (messageWindow == window)
            {
                window = IntPtr.Zero;
                PostQuitMessage(0);
            }
            return IntPtr.Zero;
        }
        return DefWindowProc(messageWindow, message, wParam, lParam);
    }
}

// Drive only the native edit in this test instance's owned dialog. Never send
// keyboard input to the desktop or to the user's active Word window.
public static class CitatePillTest
{
    // CustomDocumentProperties lacks the type info PowerShell's COM binder needs.
    public static object AddProperty(object props, string key, string value)
    {
        // The shipped template itself may already carry ZOTERO_PREF_1.
        try {
            object old = props.GetType().InvokeMember("Item", System.Reflection.BindingFlags.GetProperty,
                null, props, new object[] { key });
            RemoveProperty(old);
        }
        catch (System.Reflection.TargetInvocationException e) {
            if (!(e.InnerException is ArgumentException)) throw; // Missing property (E_INVALIDARG)
        }
        return props.GetType().InvokeMember("Add", System.Reflection.BindingFlags.InvokeMethod,
            null, props, new object[] { key, false, 4, value });
    }

    public static void RemoveProperty(object prop)
    {
        prop.GetType().InvokeMember("Delete", System.Reflection.BindingFlags.InvokeMethod,
            null, prop, null);
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern IntPtr FindWindowEx(IntPtr parent, IntPtr previous, string name, string title);
    [DllImport("user32.dll")]
    static extern IntPtr GetWindow(IntPtr hwnd, uint command);
    [DllImport("user32.dll")]
    static extern IntPtr GetDlgItem(IntPtr hwnd, int id);
    [DllImport("user32.dll")]
    static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern bool PostMessage(IntPtr hwnd, uint msg, IntPtr wp, IntPtr lp);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern IntPtr SendMessage(IntPtr hwnd, uint msg, IntPtr wp, IntPtr lp);

    [StructLayout(LayoutKind.Sequential)]
    struct GuiThreadInfo {
        public int size, flags;
        public IntPtr active, focus, capture, menu, move, caret;
        public int left, top, right, bottom;
    }
    [DllImport("user32.dll")]
    static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);

    public static bool Focused;
    public static volatile bool StopWaiting;
    public static Thread Respond(int owner, int process, string text, int key)
    {
        Focused = false;
        StopWaiting = false;
        Thread thread = new Thread(delegate() {
            DateTime end = DateTime.UtcNow.AddSeconds(4);
            while (!StopWaiting && DateTime.UtcNow < end) {
                IntPtr dlg = IntPtr.Zero;
                while ((dlg = FindWindowEx(IntPtr.Zero, dlg, "#32770", null)) != IntPtr.Zero) {
                    uint pid;
                    uint tid = GetWindowThreadProcessId(dlg, out pid);
                    if (pid != process || GetWindow(dlg, 4) != new IntPtr(owner)
                        || !IsWindowVisible(dlg)) continue;
                    IntPtr edit = GetDlgItem(dlg, 101);
                    if (edit == IntPtr.Zero) continue;
                    var info = new GuiThreadInfo();
                    info.size = Marshal.SizeOf(info);
                    Focused = GetGUIThreadInfo(tid, ref info) && info.focus == edit;
                    foreach (char c in text)
                        SendMessage(edit, 0x102, new IntPtr((int)c), IntPtr.Zero); // WM_CHAR
                    if (key > 0)
                        PostMessage(edit, 0x100, new IntPtr(key), IntPtr.Zero); // WM_KEYDOWN
                    else if (key == -1)
                        PostMessage(dlg, 6, IntPtr.Zero, IntPtr.Zero); // WA_INACTIVE
                    // A regression in Enter/Esc must not hang the Word test.
                    for (int wait = 0; wait < 100 && IsWindowVisible(dlg); wait++)
                        Thread.Sleep(10);
                    if (IsWindowVisible(dlg) && GetDlgItem(dlg, 101) == edit)
                        PostMessage(dlg, 0x10, IntPtr.Zero, IntPtr.Zero);
                    return;
                }
                Thread.Sleep(5);
            }
        });
        thread.IsBackground = true;
        thread.Start();
        return thread;
    }
}
"@

    function Assert-NativeSuccess {
        param(
            [Parameter(Mandatory = $true)] [int] $Status,
            [Parameter(Mandatory = $true)] [string] $Operation
        )

        if ($Status -eq 0) {
            return
        }

        $errorPointer = [CitateWordIntegrationNative]::GetError()
        $errorText = if ($errorPointer -eq [IntPtr]::Zero) {
            "no native error text"
        }
        else {
            [Runtime.InteropServices.Marshal]::PtrToStringUni($errorPointer)
        }
        [CitateWordIntegrationNative]::ClearError()
        throw "$Operation failed with status $Status`: $errorText"
    }

    function Set-DocumentTextAndCaret {
        param(
            [Parameter(Mandatory = $true)] [string] $Text
        )

        $document.Content.Text = $Text
        $caret = $document.Content.End - 1
        $word.Selection.SetRange($caret, $caret)
    }

    function Invoke-TokenConversion {
        param(
            [Parameter(Mandatory = $true)] [string] $Token
        )

        $tokenPointer = [Runtime.InteropServices.Marshal]::StringToHGlobalUni($Token)
        $tokenArray = [Runtime.InteropServices.Marshal]::AllocHGlobal([IntPtr]::Size)
        [Runtime.InteropServices.Marshal]::WriteIntPtr($tokenArray, $tokenPointer)
        $fieldList = [IntPtr]::Zero
        try {
            $status = [CitateWordIntegrationNative]::ConvertTokensToFields(
                $nativeDocument, $tokenArray, 1, 0, "Field", [ref] $fieldList)
            Assert-NativeSuccess $status "convertTokensToFields"
            return $fieldList
        }
        finally {
            if ($tokenArray -ne [IntPtr]::Zero) {
                [Runtime.InteropServices.Marshal]::FreeHGlobal($tokenArray)
                $tokenArray = [IntPtr]::Zero
            }
            if ($tokenPointer -ne [IntPtr]::Zero) {
                [Runtime.InteropServices.Marshal]::FreeHGlobal($tokenPointer)
                $tokenPointer = [IntPtr]::Zero
            }
        }
    }

    Write-Host "Starting isolated hidden Word..."
    $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
    if ($before -and !$TemplateOnly) {
        throw "Close all Word windows before running native connector tests"
    }
    # A new COM instance avoids taking over an open document. The native DLL can
    # fall back to the active Word process, so only exercise it with Word closed.
    $instance = New-Object -ComObject Word.Application
    $created = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before })
    if ($created.Count -ne 1 -or $instance.Visible -or $instance.Documents.Count) {
        throw "Could not identify a new empty Word instance"
    }
    $wordProcess = $created[0]
    $word = $instance
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 1
    $document = $word.Documents.Open($localTemplatePath, $false, $false)
    $word.AutomationSecurity = 3
    $document.Activate()

    Write-Host "Checking compiled template keybindings..."
    $word.Run("AutoExec")
    $word.CustomizationContext = $document
    $ctrlShiftZ = $word.BuildKeyCode(512, [ref]256, [ref]90) # wdKeyControl, wdKeyShift, wdKeyZ
    $citationBinding = $word.FindKey($ctrlShiftZ)
    if ($citationBinding.Command -notmatch "ZoteroExpandMacrosOrCite$") {
        throw "Ctrl+Shift+Z is not bound to ZoteroExpandMacrosOrCite in the compiled template"
    }
    $backslashBinding = $word.FindKey($word.BuildKeyCode(220))
    if ($backslashBinding.Command -notmatch "CitateOpenCitationPill$") {
        throw "The compiled template is missing the Word citation pill binding"
    }

    Write-Host "Checking compiled VBA integration payloads..."
    $copyDataReceiver = New-Object CitateCopyDataReceiver
    if (-not $copyDataReceiver.OwnsCitateLookup) {
        throw "The isolated receiver cannot safely intercept Word's Citate window lookup"
    }
    Set-DocumentTextAndCaret "Before \42 usc 1983"
    $payloadStopwatch = [Diagnostics.Stopwatch]::StartNew()
    $word.Run("ZoteroExpandMacrosOrCite")
    $macroPayload = $copyDataReceiver.WaitForPayload(5000)
    $payloadStopwatch.Stop()
    Assert-Equal $copyDataReceiver.LastDataType 2 "Word used an unexpected WM_COPYDATA encoding"
    if (-not $macroPayload.Contains("-ZoteroIntegrationCommand expandMacros")) {
        throw "The compiled smart shortcut did not send the expandMacros command"
    }
    if ($macroPayload -notmatch '-ZoteroIntegrationMacroContext "([^"]*)"') {
        throw "The compiled smart shortcut did not send macro context"
    }
    Assert-Equal $Matches[1].TrimEnd() "Before \42 usc 1983" `
        "The compiled smart shortcut changed the paragraph-prefix context"
    if (-not $Matches[1].EndsWith(" ")) {
        throw "The compiled smart shortcut omitted its command-line quote guard"
    }
    Write-Host ("Compiled VBA trigger/transport latency: {0:N2} ms" -f `
        $payloadStopwatch.Elapsed.TotalMilliseconds)

    Set-DocumentTextAndCaret "Before an ordinary citation"
    $word.Run("ZoteroExpandMacrosOrCite")
    $fallbackPayload = $copyDataReceiver.WaitForPayload(5000)
    if (-not $fallbackPayload.Contains("-ZoteroIntegrationCommand addEditCitation")) {
        throw "The compiled smart shortcut did not fall back to Add/Edit Citation"
    }
    if ($fallbackPayload.Contains("-ZoteroIntegrationMacroContext")) {
        throw "The no-macro fallback unexpectedly sent macro context"
    }
    Write-Host "Checking native Word citation pill..."
    function Test-LiteralBackslash([string] $Prefix, [string] $Message) {
        Set-DocumentTextAndCaret $Prefix
        # Dismiss an unexpected modal dialog so the failed assertion can run.
        $driver = [CitatePillTest]::Respond($word.ActiveWindow.Hwnd, $wordProcess.Id, "", 27)
        $word.Run("CitateOpenCitationPill")
        [CitatePillTest]::StopWaiting = $true
        if (!$driver.Join(5000) -or [CitatePillTest]::Focused) {
            throw $Message
        }
        Assert-Equal $document.Content.Text "$Prefix\`r" $Message
    }
    Test-LiteralBackslash "Before " "Receiver without a pill event should type a backslash"

    function Test-PillInput([string] $Text, [int] $Key, [string] $Expected) {
        Set-DocumentTextAndCaret "Before "
        $driver = [CitatePillTest]::Respond($word.ActiveWindow.Hwnd, $wordProcess.Id, $Text, $Key)
        $word.Run("CitateOpenCitationPill")
        if (!$driver.Join(5000) -or ![CitatePillTest]::Focused) {
            throw "The isolated Word pill did not focus its native edit"
        }
        Assert-Equal $document.Content.Text "Before $Expected`r" "Unexpected text after pill key $Key"
        if ($Expected.Length -gt 1) {
            $payload = $copyDataReceiver.WaitForPayload(2000)
            if (!$payload.Contains("-ZoteroIntegrationCommand expandMacroPill ") -or
                    !$payload.Contains('-ZoteroIntegrationMacroContext "' + $Expected + ' "')) {
                throw "Pill did not send the exact macro expression"
            }
        }
    }

    $available = [Threading.EventWaitHandle]::new($true, [Threading.EventResetMode]::ManualReset,
        "Local\Citate.MacroPill.1.$PID")
    try {
        Test-PillInput "42 usc 1983" 13 "\42 usc 1983"
        Test-PillInput "42 usc 1984`b3 " 13 "\42 usc 1983 "
        Test-PillInput "discard" 27 ""
        Test-PillInput "click away" -1 ""
        Test-PillInput "\" 0 "\"
        Test-PillInput "ncgs90-21.11(a)" 13 "\ncgs90-21.11(a)"
        Test-PillInput "" 13 ""

        Test-LiteralBackslash "C:" "Backslash inside a path should stay literal"
        foreach ($data in @('<data><prefs><pref name="inlineMacroCapture" value="false"/></prefs></data>',
                '{"prefs":{"inlineMacroCapture":false},"dataVersion":4}',
                '<data><prefs><pref name="fieldType" value="Bookmark"/></prefs></data>',
                '{"prefs":{"fieldType":"Bookmark"},"dataVersion":4}')) {
            # Split inside the preference name, like Word's property chunking.
            $split = if ($data.Contains("MacroCapture")) { $data.IndexOf("MacroCapture") } else { $data.IndexOf("Type") }
            $props = $document.CustomDocumentProperties
            $first = [CitatePillTest]::AddProperty($props, "ZOTERO_PREF_1", $data.Substring(0, $split))
            $second = [CitatePillTest]::AddProperty($props, "ZOTERO_PREF_2", $data.Substring($split))
            Test-LiteralBackslash "Before " "Disabled or bookmark document should type a backslash"
            [CitatePillTest]::RemoveProperty($first)
            [CitatePillTest]::RemoveProperty($second)
        }
    }
    finally {
        $available.Dispose()
    }
    $copyDataReceiver.Dispose()
    $copyDataReceiver = $null
    if ($TemplateOnly) {
        Write-Host "PASS: compiled shortcut, native pill, cancellation, preferences and payloads"
        return
    }


    Write-Host "Attaching native connector..."
    $status = [CitateWordIntegrationNative]::GetDocument($document.FullName, [ref] $nativeDocument)
    Assert-NativeSuccess $status "getDocument"

    $token = "\42 usc 1983"
    Set-DocumentTextAndCaret "Before $token"
    Write-Host "Checking exact trailing-token conversion..."
    $fieldList = Invoke-TokenConversion $token
    if ($fieldList -eq [IntPtr]::Zero) {
        throw "Exact trailing token was not converted"
    }
    Assert-Equal $document.Fields.Count 1 "Exact trailing token did not create one field"
    if ($document.Fields.Item(1).Code.Text -notmatch "ZOTERO_TEMP") {
        throw "Converted field does not have the expected temporary Citate code"
    }
    if ($document.Content.Text.Contains($token)) {
        throw "Exact trailing token remained in the document after conversion"
    }
    [CitateWordIntegrationNative]::FreeData($fieldList)
    $fieldList = [IntPtr]::Zero

    Write-Host "Measuring repeated native conversion latency..."
    $conversionTimes = @()
    for ($iteration = 0; $iteration -lt 20; $iteration++) {
        Set-DocumentTextAndCaret "Before $token"
        $conversionStopwatch = [Diagnostics.Stopwatch]::StartNew()
        $fieldList = Invoke-TokenConversion $token
        $conversionStopwatch.Stop()
        if ($fieldList -eq [IntPtr]::Zero) {
            throw "Timed trailing-token conversion did not create a field"
        }
        $conversionTimes += $conversionStopwatch.Elapsed.TotalMilliseconds
        [CitateWordIntegrationNative]::FreeData($fieldList)
        $fieldList = [IntPtr]::Zero
    }
    $sortedConversionTimes = @($conversionTimes | Sort-Object)
    $medianConversionTime = $sortedConversionTimes[[Math]::Floor($sortedConversionTimes.Count / 2)]
    $p95ConversionTime = $sortedConversionTimes[[Math]::Ceiling($sortedConversionTimes.Count * 0.95) - 1]
    Write-Host ("Native exact-range conversion latency (20 runs): median {0:N2} ms; p95 {1:N2} ms" -f `
        $medianConversionTime, $p95ConversionTime)

    Set-DocumentTextAndCaret "Before $token x"
    Write-Host "Checking moved-caret safeguard..."
    $fieldList = Invoke-TokenConversion $token
    Assert-Equal $fieldList ([IntPtr]::Zero) "Moved caret unexpectedly converted stale text"
    Assert-Equal $document.Fields.Count 0 "Moved caret unexpectedly created a field"
    if (-not $document.Content.Text.Contains($token)) {
        throw "Moved-caret safeguard modified the token text"
    }

    Write-Host "Checking existing-field safeguard..."
    $document.Content.Text = "Before "
    $insertRange = $document.Content.Duplicate
    $insertRange.SetRange($document.Content.End - 1, $document.Content.End - 1)
    $existingField = $document.Fields.Add($insertRange, 35, "{Citation}", $true) # wdFieldQuote
    $existingResult = $existingField.Result
    $existingResult.Text = $token
    $word.Selection.SetRange($existingResult.End, $existingResult.End)
    $fieldList = Invoke-TokenConversion $token
    Assert-Equal $fieldList ([IntPtr]::Zero) "Text inside an existing field was converted"
    Assert-Equal $document.Fields.Count 1 "Existing-field safeguard changed the field count"
    if (-not $existingResult.Text.Contains($token)) {
        throw "Existing-field safeguard modified the field result"
    }
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($existingResult) | Out-Null
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($existingField) | Out-Null
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($insertRange) | Out-Null

    Write-Host "Checking non-collapsed-selection safeguard..."
    Set-DocumentTextAndCaret "Before $token"
    $selectionEnd = $document.Content.End - 1
    $word.Selection.SetRange($selectionEnd - 1, $selectionEnd)
    $fieldList = Invoke-TokenConversion $token
    Assert-Equal $fieldList ([IntPtr]::Zero) "A non-collapsed selection unexpectedly converted text"
    Assert-Equal $document.Fields.Count 0 "A non-collapsed selection unexpectedly created a field"
    if (-not $document.Content.Text.Contains($token)) {
        throw "Non-collapsed-selection safeguard modified the token text"
    }

    Write-Host "Completing native command..."
    $status = [CitateWordIntegrationNative]::Cleanup($nativeDocument)
    Assert-NativeSuccess $status "cleanup"
    $status = [CitateWordIntegrationNative]::Complete($nativeDocument)
    Assert-NativeSuccess $status "complete"
    [CitateWordIntegrationNative]::FreeDocument($nativeDocument)
    $nativeDocument = [IntPtr]::Zero

    Write-Host "PASS: compiled keybindings/payloads, exact trailing macro conversion, and native safety guards"
}
finally {
    if ($copyDataReceiver) {
        try { $copyDataReceiver.Dispose() } catch {}
    }
    if ($fieldList -ne [IntPtr]::Zero) {
        try { [CitateWordIntegrationNative]::FreeData($fieldList) } catch {}
    }
    if ($nativeDocument -ne [IntPtr]::Zero) {
        try { [CitateWordIntegrationNative]::Cleanup($nativeDocument) | Out-Null } catch {}
        try { [CitateWordIntegrationNative]::Complete($nativeDocument) | Out-Null } catch {}
        try { [CitateWordIntegrationNative]::FreeDocument($nativeDocument) } catch {}
    }
    if ($document) {
        try { $document.Close([ref]0) } catch {}
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) | Out-Null
    }
    if ($word) {
        try { $word.Quit([ref]0) } catch {}
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) | Out-Null
    }
    if ($wordProcess -and -not $wordProcess.HasExited) {
        Stop-Process -Id $wordProcess.Id -Force
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $testDirectory) {
        Remove-Item -LiteralPath $testDirectory -Recurse -Force
    }
}
