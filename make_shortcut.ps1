# Creates a "Course File" shortcut on the Desktop that opens the app without a command window.
$ErrorActionPreference = "Stop"
$here = $PSScriptRoot

# Use the same Python that "pip install -r requirements.txt" installed the libraries into.
$python = $null
foreach ($candidate in @("python", "py")) {
    try {
        $exe = (& $candidate -c "import sys; print(sys.executable)" 2>$null | Select-Object -Last 1)
        if ($exe -and (Test-Path $exe)) { $python = $exe.Trim(); break }
    } catch { }
}
if (-not $python) {
    Write-Host "Python was not found. Install Python, then run this again." -ForegroundColor Red
    exit 1
}
$pythonw = Join-Path (Split-Path $python) "pythonw.exe"
if (-not (Test-Path $pythonw)) { $pythonw = $python }

$desktop = [Environment]::GetFolderPath("Desktop")
$link = Join-Path $desktop "Course File.lnk"
$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($link)
$shortcut.TargetPath = $pythonw
$shortcut.Arguments = '"' + (Join-Path $here "Course File.pyw") + '"'
$shortcut.WorkingDirectory = $here
$shortcut.IconLocation = (Join-Path $here "assets\course_file.ico") + ",0"
$shortcut.Description = "Course File and CRC app"
$shortcut.Save()

Write-Host "Shortcut created: $link" -ForegroundColor Green
Write-Host "Python used: $pythonw"
