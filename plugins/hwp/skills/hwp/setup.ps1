param(
  # Path to FilePathCheckerModuleExample.dll downloaded from the Hancom developer site.
  [Parameter(Mandatory)][string]$Dll
)
# Registers Hancom's file-path security module so automation runs without
# the "allow access?" popup. Writes one value under HKCU (no admin needed).
$ErrorActionPreference = 'Stop'
$Dll = (Resolve-Path -LiteralPath $Dll).Path
$key = 'HKCU:\Software\HNC\HwpAutomation\Modules'
New-Item -Path $key -Force | Out-Null
Set-ItemProperty -Path $key -Name 'FilePathCheckerModuleExample' -Value $Dll
"registered: $Dll"
