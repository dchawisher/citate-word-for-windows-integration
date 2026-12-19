param(
    [Parameter(Mandatory = $true)]
    [string] $DllPath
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
    if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
        throw "Close all Word windows before running this focused test"
    }
    $wordPath = (Get-ItemProperty "Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE").'(default)'
    if (-not $wordPath) {
        throw "Could not locate WINWORD.EXE"
    }
    $wordProcess = Start-Process -FilePath $wordPath -ArgumentList "/Automation -Embedding /a /q /n" -PassThru
    $activationDeadline = [DateTime]::UtcNow.AddSeconds(20)
    while (-not $word -and [DateTime]::UtcNow -lt $activationDeadline) {
        try {
            $word = [Runtime.InteropServices.Marshal]::GetActiveObject("Word.Application")
        }
        catch {
            Start-Sleep -Milliseconds 100
        }
    }
    if (-not $word) {
        throw "Isolated Word instance did not register for COM automation within 20 seconds"
    }

    Write-Host "Word registered; waiting for COM readiness..."
    $readinessDeadline = [DateTime]::UtcNow.AddSeconds(20)
    while (-not $document -and [DateTime]::UtcNow -lt $readinessDeadline) {
        try {
            $word.Visible = $false
            Write-Host "Word visibility configured."
            $word.DisplayAlerts = 0
            Write-Host "Word alerts configured."
            $word.AutomationSecurity = 1
            $document = $word.Documents.Open($localTemplatePath, $false, $false)
        }
        catch [Runtime.InteropServices.COMException] {
            if ($_.Exception.HResult -ne -2147418111) { # RPC_E_CALL_REJECTED
                throw
            }
            Start-Sleep -Milliseconds 100
        }
    }
    if (-not $document) {
        throw "Isolated Word instance did not become ready within 20 seconds"
    }
    $document.Activate()

    Write-Host "Checking compiled template keybindings..."
    $word.Run("AutoExec")
    $word.CustomizationContext = $document
    $ctrlShiftZ = $word.BuildKeyCode(512, 256, 90) # wdKeyControl, wdKeyShift, wdKeyZ
    $citationBinding = $word.FindKey($ctrlShiftZ)
    if ($citationBinding.Command -notmatch "ZoteroExpandMacrosOrCite$") {
        throw "Ctrl+Shift+Z is not bound to ZoteroExpandMacrosOrCite in the compiled template"
    }
    $backslashBinding = $word.FindKey($word.BuildKeyCode(220))
    if ($backslashBinding.Command -match "CitateMacroPillTrigger|ZoteroExpandMacrosOrCite") {
        throw "The compiled template still intercepts the ordinary backslash key"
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
    $copyDataReceiver.Dispose()
    $copyDataReceiver = $null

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
        try { $document.Close(0) } catch {}
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) | Out-Null
    }
    if ($word) {
        try { $word.Quit() } catch {}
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
