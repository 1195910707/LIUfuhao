$ErrorActionPreference = "Stop"

$AddinDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$CsPath = Join-Path $AddinDir "WordSciAIAddin.cs"
$DllPath = Join-Path $AddinDir "WordSciAIAddin.dll"
$CscPath = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

if (-not (Test-Path $CscPath)) {
    throw "64-bit csc.exe not found at $CscPath"
}

Write-Host "[1/3] Compiling WordSciAIAddin.dll (x64)..."
& $CscPath /nologo /target:library /platform:x64 /optimize+ /out:$DllPath $CsPath
if ($LASTEXITCODE -ne 0) {
    throw "csc.exe compilation failed with exit code $LASTEXITCODE"
}

$Clsid = "{D4E7A2C1-8F3B-4A9E-B1C2-5E6F7A8B9C0D}"
$ProgId = "WordSciAI.Connect"
$AsmName = "WordSciAIAddin, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
$Asm = [System.Reflection.AssemblyName]::GetAssemblyName($DllPath)
$AsmFullName = $Asm.FullName
$AsmVersion = $Asm.Version.ToString()
$CodeBase = ([System.Uri]$DllPath).AbsoluteUri

Write-Host "[2/3] Registering COM keys under HKCU (no admin required)..."
$ProgIdPath = "HKCU:\Software\Classes\$ProgId"
New-Item -Path $ProgIdPath -Force | Out-Null
Set-ItemProperty -Path $ProgIdPath -Name "(Default)" -Value $ProgId
New-Item -Path "$ProgIdPath\CLSID" -Force | Out-Null
Set-ItemProperty -Path "$ProgIdPath\CLSID" -Name "(Default)" -Value $Clsid

$ClsidPath = "HKCU:\Software\Classes\CLSID\$Clsid"
New-Item -Path $ClsidPath -Force | Out-Null
Set-ItemProperty -Path $ClsidPath -Name "(Default)" -Value $ProgId

$InprocPath = "$ClsidPath\InprocServer32"
New-Item -Path $InprocPath -Force | Out-Null
Set-ItemProperty -Path $InprocPath -Name "(Default)" -Value "mscoree.dll"
Set-ItemProperty -Path $InprocPath -Name "ThreadingModel" -Value "Both"
Set-ItemProperty -Path $InprocPath -Name "Class" -Value $ProgId
Set-ItemProperty -Path $InprocPath -Name "Assembly" -Value $AsmFullName
Set-ItemProperty -Path $InprocPath -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty -Path $InprocPath -Name "CodeBase" -Value $CodeBase

$VerPath = "$InprocPath\$AsmVersion"
New-Item -Path $VerPath -Force | Out-Null
Set-ItemProperty -Path $VerPath -Name "Class" -Value $ProgId
Set-ItemProperty -Path $VerPath -Name "Assembly" -Value $AsmFullName
Set-ItemProperty -Path $VerPath -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty -Path $VerPath -Name "CodeBase" -Value $CodeBase

New-Item -Path "$ClsidPath\ProgId" -Force | Out-Null
Set-ItemProperty -Path "$ClsidPath\ProgId" -Name "(Default)" -Value $ProgId

New-Item -Path "$ClsidPath\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" -Force | Out-Null

$WordAddinPath = "HKCU:\Software\Microsoft\Office\Word\Addins\$ProgId"
New-Item -Path $WordAddinPath -Force | Out-Null
Set-ItemProperty -Path $WordAddinPath -Name "FriendlyName" -Value "SCI AI 论文写作助手"
Set-ItemProperty -Path $WordAddinPath -Name "Description" -Value "SCI Paper Polishing and Reviewer Comments Add-in"
Set-ItemProperty -Path $WordAddinPath -Name "LoadBehavior" -Value 3 -Type DWord

Write-Host "[3/3] Verifying 64-bit COM activation..."
$Type = [Type]::GetTypeFromProgID($ProgId, $true)
$Obj = [Activator]::CreateInstance($Type)
$Xml = $Obj.GetCustomUI("Microsoft.Word.Document")
if ($Xml -match "TabSciAI") {
    Write-Host "COM Activation OK: TabSciAI"
} else {
    throw "GetCustomUI returned unexpected XML: $Xml"
}
