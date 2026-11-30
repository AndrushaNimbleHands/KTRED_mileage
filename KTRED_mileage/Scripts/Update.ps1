param(
    [int]$ProcessId,
    [string]$SourceDirectory,
    [string]$TargetDirectory,
    [string]$ExecutableName
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms

$BackupDirectory = Join-Path $PSScriptRoot 'Backup'
$BackupCompleted = $false

try {
    Wait-Process -Id $ProcessId -ErrorAction SilentlyContinue

    New-Item -ItemType Directory `
        -Path $BackupDirectory -Force | Out-Null

    Get-ChildItem -LiteralPath $TargetDirectory -Force |
        Where-Object { $_.Name -ne '.env' } |
        Copy-Item -Destination $BackupDirectory -Recurse -Force

    $BackupCompleted = $true

    Get-ChildItem -LiteralPath $TargetDirectory -Force |
        Where-Object { $_.Name -ne '.env' } |
        Remove-Item -Recurse -Force

    Get-ChildItem -LiteralPath $SourceDirectory -Force |
        Where-Object { $_.Name -ne '.env' } |
        Copy-Item -Destination $TargetDirectory -Recurse -Force

    $ExecutablePath = Join-Path $TargetDirectory $ExecutableName

    if (-not (Test-Path -LiteralPath $ExecutablePath)) {
        throw 'Executable file not found.'
    }

    Start-Process -FilePath $ExecutablePath `
        -WorkingDirectory $TargetDirectory

    Remove-Item -LiteralPath $PSScriptRoot `
        -Recurse -Force -ErrorAction SilentlyContinue
}
catch {
    $UpdateError = $_.Exception.Message

    if ($BackupCompleted) {
        try {
            Get-ChildItem -LiteralPath $TargetDirectory -Force |
                Where-Object { $_.Name -ne '.env' } |
                Remove-Item -Recurse -Force

            Get-ChildItem -LiteralPath $BackupDirectory -Force |
                Copy-Item -Destination $TargetDirectory -Recurse -Force

            $ExecutablePath = Join-Path $TargetDirectory $ExecutableName

            Start-Process -FilePath $ExecutablePath `
                -WorkingDirectory $TargetDirectory
        }
        catch {
            $UpdateError += [Environment]::NewLine +
                $_.Exception.Message
        }
    }

    [System.Windows.Forms.MessageBox]::Show(
        $UpdateError,
        'Update error'
    ) | Out-Null

    exit 1
}