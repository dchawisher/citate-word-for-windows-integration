# Standalone native tests. Builds/runs a console harness with fake COM; never starts Word or Citate.
$ErrorActionPreference = 'Stop'
$source = Join-Path (Split-Path $PSScriptRoot) 'build\zoteroWinWordIntegration'
$work = Join-Path $env:TEMP ('citate-word-log-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $work | Out-Null
try {
    Get-ChildItem $source -Filter '*.h' | Copy-Item -Destination $work
    Copy-Item (Join-Path $source 'wordDebugLog.cpp') $work
    Copy-Item (Join-Path $PSScriptRoot 'test-debug-logging.cpp') $work
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    $vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 Microsoft.VisualStudio.Component.VC.ATLMFC -property installationPath
    if (!$vs) { throw 'Visual Studio C++ x64 and MFC tools are required.' }
    $batch = @"
@echo off
call "$vs\Common7\Tools\VsDevCmd.bat" -arch=x64 >nul
if errorlevel 1 exit /b %errorlevel%
cd /d "%~dp0"
cl /nologo /EHsc /MT /D_UNICODE /DUNICODE test-debug-logging.cpp wordDebugLog.cpp /Fe:test-debug-logging.exe /link /SUBSYSTEM:CONSOLE
exit /b %errorlevel%
"@
    $batchPath = Join-Path $work 'build.cmd'
    Set-Content -Path $batchPath -Value $batch -Encoding ASCII
    & $env:ComSpec /d /c $batchPath
    if ($LASTEXITCODE) { throw 'Native logging test build failed.' }
    $exe = Join-Path $work 'test-debug-logging.exe'
    $log = Join-Path $work ('native-' + [char]0x00E9 + '.log')
    & $exe $log
    if ($LASTEXITCODE) { throw 'Native logging tests failed.' }
    & $exe $log '--unfinished'
    if ($LASTEXITCODE) { throw 'Interrupted-call test failed.' }
    $lastLine = Get-Content $log | Select-Object -Last 1
    if ($lastLine -notmatch 'BEGIN test::interrupted-call') {
        throw 'The final BEGIN record did not survive process exit without cleanup.'
    }
    Write-Host 'PASS unfinished call remains on disk after process exit without cleanup'
}
finally {
    Remove-Item -Recurse -Force $work
}
