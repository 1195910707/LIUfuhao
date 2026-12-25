$ErrorActionPreference = "SilentlyContinue"

$Clsid = "{D4E7A2C1-8F3B-4A9E-B1C2-5E6F7A8B9C0D}"
$ProgId = "WordSciAI.Connect"

Remove-Item -Path "HKCU:\Software\Microsoft\Office\Word\Addins\$ProgId" -Recurse -Force
Remove-Item -Path "HKCU:\Software\Classes\CLSID\$Clsid" -Recurse -Force
Remove-Item -Path "HKCU:\Software\Classes\$ProgId" -Recurse -Force

Write-Host "WordSciAI Ribbon Add-in unregistered from HKCU."
