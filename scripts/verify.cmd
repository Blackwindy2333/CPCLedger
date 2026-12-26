param([string]$Platform = "x86")

& "$PSScriptRoot\..\scripts\verify-release.ps1" -Platform $Platform
