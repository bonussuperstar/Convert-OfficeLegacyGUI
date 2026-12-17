#requires -Version 5.1
<#
.SYNOPSIS
    Conversor gràfic de fitxers .doc i .xls a .docx i .xlsx amb Mode fàcil (Drag & Drop) i Mode avançat.
.NOTES
    - Compatible amb execució directa (.ps1) i compilació amb ps2exe (-noConsole -STA).
    - Desar el fitxer en format UTF-8 amb BOM per preservar els accents a PowerShell 5.1.
    - S'obre sempre en Mode fàcil per defecte: arrossegar fitxers/carpetes els converteix a l'instant
      a la mateixa carpeta. Inclou botó per commutar al Mode avançat.
    - Desa la configuració i el log opcional d'errors únicament a la carpeta local de
      l'script/executable, sense tocar %APPDATA%.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()
[System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)

# Comprovació de fil STA (compatible amb Set-StrictMode -Version Latest a PowerShell 5.1)
if ([System.Threading.Thread]::CurrentThread.GetApartmentState().ToString() -ne 'STA') {
    [System.Windows.Forms.MessageBox]::Show(
        "Aquest script s'ha d'executar en mode STA (powershell.exe -STA o ps2exe -STA).",
        "Error d'execució",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
}

#region Utilitats de rutes, configuració, log, detecció d'eines i inspecció de fitxers

function Get-AppDirectory {
    if ($PSScriptRoot -and (Test-Path -LiteralPath $PSScriptRoot)) {
        return $PSScriptRoot
    }
    try {
        $procPath = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
        if ($procPath -and (Test-Path -LiteralPath $procPath)) {
            $exeName = [System.IO.Path]::GetFileNameWithoutExtension($procPath)
            if ($exeName -notin @('powershell', 'pwsh', 'powershell_ise')) {
                return [System.IO.Path]::GetDirectoryName($procPath)
            }
        }
    } catch { }
    return [System.AppDomain]::CurrentDomain.BaseDirectory.TrimEnd('\')
}

$script:AppDir          = Get-AppDirectory
$script:ConfigPath      = Join-Path $script:AppDir 'Convert-OfficeLegacyGUI.config.json'
$script:AddedPaths      = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$script:IsConverting    = $false
$script:CancelRequested = $false
$script:CurrentMode     = 'Easy'
$script:IsDragOverEasy  = $false
$script:LastEasyDestDir = ''

function Get-DefaultConfig {
    return [ordered]@{
        OutputMode        = 'SameFolder'
        CommonFolder      = ''
        Overwrite         = $false
        IncludeSubfolders = $true
        UnblockMotW       = $false
        EnableErrorLog    = $false
        Engine            = 'Auto'
    }
}

function Get-JsonPropertyValue {
    param(
        [object]$Object,
        [string]$Name,
        [object]$DefaultValue
    )
    if ($null -eq $Object) { return $DefaultValue }
    $prop = $Object.PSObject.Properties[$Name]
    if ($null -ne $prop -and $null -ne $prop.Value) {
        return $prop.Value
    }
    return $DefaultValue
}

function Save-Config {
    param([System.Collections.IDictionary]$ConfigData)
    try {
        $json = $ConfigData | ConvertTo-Json -Depth 3
        [System.IO.File]::WriteAllText($script:ConfigPath, $json, [System.Text.UTF8Encoding]::new($false))
    } catch { }
}

function Load-Config {
    $cfg = Get-DefaultConfig
    if (Test-Path -LiteralPath $script:ConfigPath) {
        try {
            $raw  = Get-Content -LiteralPath $script:ConfigPath -Raw -Encoding UTF8
            $json = $raw | ConvertFrom-Json
            $cfg.OutputMode        = [string](Get-JsonPropertyValue $json 'OutputMode'        $cfg.OutputMode)
            $cfg.CommonFolder      = [string](Get-JsonPropertyValue $json 'CommonFolder'      $cfg.CommonFolder)
            $cfg.Overwrite         = [bool](Get-JsonPropertyValue   $json 'Overwrite'         $cfg.Overwrite)
            $cfg.IncludeSubfolders = [bool](Get-JsonPropertyValue   $json 'IncludeSubfolders' $cfg.IncludeSubfolders)
            $cfg.UnblockMotW       = [bool](Get-JsonPropertyValue   $json 'UnblockMotW'       $cfg.UnblockMotW)
            $cfg.EnableErrorLog    = [bool](Get-JsonPropertyValue   $json 'EnableErrorLog'    $cfg.EnableErrorLog)
            $cfg.Engine            = [string](Get-JsonPropertyValue $json 'Engine'            $cfg.Engine)
        } catch { }
    }
    return $cfg
}

function Format-ExceptionDetail {
    param([System.Exception]$Ex)
    if ($null -eq $Ex) { return "Sense detall d'excepció" }
    $hr = 'N/A'
    try { $hr = ('0x{0:X8}' -f $Ex.HResult) } catch { }
    $typeName = $Ex.GetType().FullName
    $msg      = ($Ex.Message -replace "[\r\n]+", ' ').Trim()
    $inner    = ''
    if ($null -ne $Ex.InnerException) {
        $innerMsg = ($Ex.InnerException.Message -replace "[\r\n]+", ' ').Trim()
        $inner    = " | Inner: $innerMsg"
    }
    return "[$typeName | HRESULT $hr] $msg$inner"
}

function New-ErrorLogEntry {
    param(
        [string]$SourcePath,
        [string]$DeclaredExt,
        [object]$RealFormat,
        [bool]$HasMotW,
        [bool]$MotWRemoved,
        [string]$DestPath,
        [System.Collections.Generic.List[string]]$Attempts,
        [string]$FinalError
    )

    $fileSize = 'N/A'
    try {
        if (Test-Path -LiteralPath $SourcePath) {
            $fi = Get-Item -LiteralPath $SourcePath -ErrorAction SilentlyContinue
            if ($null -ne $fi) { $fileSize = "$($fi.Length) bytes" }
        }
    } catch { }

    return [PSCustomObject]@{
        Timestamp       = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        FileName        = [System.IO.Path]::GetFileName($SourcePath)
        SourcePath      = $SourcePath
        FileSize        = $fileSize
        DeclaredExt     = $DeclaredExt
        RealFormatCode  = [string]$RealFormat.Code
        RealFormatLabel = [string]$RealFormat.Label
        TempExt         = [string]$RealFormat.TempExt
        HasMotW         = $HasMotW
        MotWRemoved     = $MotWRemoved
        DestPath        = $DestPath
        Attempts        = @($Attempts)
        FinalError      = ($FinalError -replace "[\r\n]+", ' ').Trim()
    }
}

function Write-ErrorLogFile {
    param(
        [string]$AppDir,
        [string]$EngineMode,
        [string]$WordConvPath,
        [string]$ExcelCnvPath,
        [string]$SofficePath,
        [bool]$UnblockMotW,
        [bool]$Overwrite,
        [string]$OutputMode,
        [int]$OkCount,
        [int]$SkipCount,
        [int]$ErrCount,
        [System.Collections.Generic.List[object]]$Entries
    )

    if ($null -eq $Entries -or $Entries.Count -eq 0) { return $null }

    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $logPath   = Join-Path $AppDir "Convert-OfficeLegacyGUI_errors_$timestamp.log"

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('========================================================================')
    [void]$sb.AppendLine("Convert-OfficeLegacyGUI — Registre d'errors")
    [void]$sb.AppendLine('========================================================================')
    [void]$sb.AppendLine("Data/hora:     $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    [void]$sb.AppendLine("PowerShell:    $($PSVersionTable.PSVersion)")
    [void]$sb.AppendLine("OS:            $([System.Environment]::OSVersion.VersionString)")
    [void]$sb.AppendLine("Carpeta app:   $AppDir")
    [void]$sb.AppendLine("Mode actiu:    $($script:CurrentMode)")
    [void]$sb.AppendLine("Motor triat:   $EngineMode")
    [void]$sb.AppendLine("Destí:         $OutputMode")
    [void]$sb.AppendLine("Sobreescriure: $Overwrite")
    [void]$sb.AppendLine("Unblock MotW:  $UnblockMotW")
    [void]$sb.AppendLine("wordconv.exe:  $(if ($WordConvPath) { $WordConvPath } else { 'NO TROBAT' })")
    [void]$sb.AppendLine("excelcnv.exe:  $(if ($ExcelCnvPath) { $ExcelCnvPath } else { 'NO TROBAT' })")
    [void]$sb.AppendLine("soffice.exe:   $(if ($SofficePath)  { $SofficePath }  else { 'NO TROBAT' })")
    [void]$sb.AppendLine("Resum lot:     $OkCount OK, $SkipCount omesos, $ErrCount error(s)")
    [void]$sb.AppendLine('')

    $idx = 1
    foreach ($e in $Entries) {
        [void]$sb.AppendLine('------------------------------------------------------------------------')
        [void]$sb.AppendLine("[$idx] $($e.Timestamp) | $($e.FileName)")
        [void]$sb.AppendLine("  Origen:       $($e.SourcePath) (longitud: $($e.SourcePath.Length), mida: $($e.FileSize))")
        [void]$sb.AppendLine("  Ext / Format: $($e.DeclaredExt) | $($e.RealFormatCode) ($($e.RealFormatLabel)) | TempExt: $($e.TempExt)")
        [void]$sb.AppendLine("  MotW:         $($e.HasMotW) (desbloquejat a còpia temporal: $($e.MotWRemoved))")
        [void]$sb.AppendLine("  Destí:        $($e.DestPath) (longitud: $($e.DestPath.Length))")
        if ($e.Attempts.Count -gt 0) {
            [void]$sb.AppendLine("  Traça d'intents:")
            foreach ($att in $e.Attempts) {
                [void]$sb.AppendLine("    - $att")
            }
        }
        [void]$sb.AppendLine("  Error final:  $($e.FinalError)")
        [void]$sb.AppendLine('')
        $idx++
    }

    try {
        [System.IO.File]::WriteAllText($logPath, $sb.ToString(), [System.Text.UTF8Encoding]::new($true))
        return $logPath
    } catch {
        return $null
    }
}

function Find-OfficeCliTool {
    param(
        [ValidateSet('wordconv.exe', 'excelcnv.exe')]
        [string]$ToolName
    )

    $candidateDirs = [System.Collections.Generic.List[string]]::new()

    # 1. Claus App Paths del registre (winword.exe / excel.exe)
    $hostExe = if ($ToolName -eq 'wordconv.exe') { 'winword.exe' } else { 'excel.exe' }
    $appPathKeys = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$hostExe",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\$hostExe",
        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$hostExe"
    )
    foreach ($k in $appPathKeys) {
        try {
            if (Test-Path -LiteralPath $k) {
                $props = Get-ItemProperty -LiteralPath $k -ErrorAction SilentlyContinue
                if ($null -ne $props) {
                    $pProp = $props.PSObject.Properties['Path']
                    if ($null -ne $pProp -and -not [string]::IsNullOrWhiteSpace([string]$pProp.Value)) {
                        $candidateDirs.Add(([string]$pProp.Value).TrimEnd('\'))
                    }
                    $defProp = $props.PSObject.Properties['(default)']
                    if ($null -ne $defProp -and -not [string]::IsNullOrWhiteSpace([string]$defProp.Value)) {
                        $exePath = ([string]$defProp.Value).Trim('"')
                        $dir = [System.IO.Path]::GetDirectoryName($exePath)
                        if ($dir) { $candidateDirs.Add($dir) }
                    }
                }
            }
        } catch { }
    }

    # 2. Claus Click-to-Run i InstallRoot d'Office
    $officeSubApp = if ($ToolName -eq 'wordconv.exe') { 'Word' } else { 'Excel' }
    $regInstallKeys = @(
        'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
        "HKLM:\SOFTWARE\Microsoft\Office\16.0\$officeSubApp\InstallRoot",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\$officeSubApp\InstallRoot",
        "HKLM:\SOFTWARE\Microsoft\Office\15.0\$officeSubApp\InstallRoot",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\15.0\$officeSubApp\InstallRoot",
        "HKLM:\SOFTWARE\Microsoft\Office\14.0\$officeSubApp\InstallRoot",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\14.0\$officeSubApp\InstallRoot"
    )
    foreach ($k in $regInstallKeys) {
        try {
            if (Test-Path -LiteralPath $k) {
                $props = Get-ItemProperty -LiteralPath $k -ErrorAction SilentlyContinue
                if ($null -ne $props) {
                    foreach ($propName in @('Path', 'ClientFolder')) {
                        $pr = $props.PSObject.Properties[$propName]
                        if ($null -ne $pr -and -not [string]::IsNullOrWhiteSpace([string]$pr.Value)) {
                            $val = ([string]$pr.Value).TrimEnd('\')
                            $candidateDirs.Add($val)
                            $candidateDirs.Add((Join-Path $val 'root\Office16'))
                            $candidateDirs.Add((Join-Path $val 'Office16'))
                        }
                    }
                }
            }
        } catch { }
    }

    # 3. Directoris habituals d'instal·lació d'Office
    $roots = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    $relDirs = @(
        'Microsoft Office\root\Office16',
        'Microsoft Office\Office16',
        'Microsoft Office\root\Office15',
        'Microsoft Office\Office15',
        'Microsoft Office 15\root\office15',
        'Microsoft Office\Office14',
        'Microsoft Office\Office12'
    )
    foreach ($r in $roots) {
        foreach ($rel in $relDirs) {
            $candidateDirs.Add((Join-Path $r $rel))
        }
    }

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($d in $candidateDirs) {
        if ([string]::IsNullOrWhiteSpace($d)) { continue }
        if ($seen.Add($d)) {
            $full = Join-Path $d $ToolName
            if (Test-Path -LiteralPath $full) {
                return $full
            }
        }
    }

    $cmd = Get-Command $ToolName -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

function Find-LibreOfficePath {
    $candidates = @(
        (Join-Path $env:ProgramFiles 'LibreOffice\program\soffice.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'LibreOffice\program\soffice.exe')
    )
    foreach ($p in $candidates) {
        if ($p -and (Test-Path -LiteralPath $p)) { return $p }
    }
    $cmd = Get-Command 'soffice.exe' -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

function Get-DetectedToolsSummary {
    $found = [System.Collections.Generic.List[string]]::new()
    if (Find-OfficeCliTool -ToolName 'wordconv.exe') { $found.Add('wordconv') }
    if (Find-OfficeCliTool -ToolName 'excelcnv.exe') { $found.Add('excelcnv') }
    if (Find-LibreOfficePath)                        { $found.Add('LibreOffice') }
    if ($found.Count -eq 0) {
        return 'Detectats CLI/LO: cap (només Office COM)'
    }
    return ('Detectats CLI/LO: ' + ($found -join ', '))
}

function Release-ComObjectSafe {
    param($ComObject)
    if ($null -ne $ComObject) {
        try {
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject)
        } catch { }
    }
}

function Test-HasMotW {
    param([string]$Path)
    try {
        $stream = Get-Item -LiteralPath $Path -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue
        return ($null -ne $stream)
    } catch {
        return $false
    }
}

function Remove-MotWFromTempFile {
    param([string]$TempPath)
    try {
        Unblock-File -LiteralPath $TempPath -ErrorAction SilentlyContinue
    } catch { }
    try {
        Remove-Item -LiteralPath $TempPath -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue
    } catch { }
}

function Test-IsValidOoxmlFile {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    $fs = $null
    try {
        $fs = New-Object System.IO.FileStream(
            $Path,
            [System.IO.FileMode]::Open,
            [System.IO.FileAccess]::Read,
            [System.IO.FileShare]::ReadWrite
        )
        if ($fs.Length -lt 22) { return $false }
        $hdr = New-Object byte[] 4
        $n = $fs.Read($hdr, 0, 4)
        return ($n -eq 4 -and $hdr[0] -eq 0x50 -and $hdr[1] -eq 0x4B -and $hdr[2] -eq 0x03 -and $hdr[3] -eq 0x04)
    } catch {
        return $false
    } finally {
        if ($null -ne $fs) { $fs.Dispose() }
    }
}

function Get-FileRealFormat {
    param(
        [string]$Path,
        [string]$DeclaredExt
    )

    $defaultTempExt = $DeclaredExt.ToLowerInvariant()
    $fs = $null
    try {
        $fs = New-Object System.IO.FileStream(
            $Path,
            [System.IO.FileMode]::Open,
            [System.IO.FileAccess]::Read,
            [System.IO.FileShare]::ReadWrite
        )
        if ($fs.Length -eq 0) {
            return [PSCustomObject]@{ Code = 'Empty'; Label = 'Buit (0 B)'; IsFake = $true; TempExt = $defaultTempExt }
        }

        $maxRead = [int][Math]::Min(512L, $fs.Length)
        $buf = New-Object byte[] $maxRead
        $read = $fs.Read($buf, 0, $maxRead)
    } catch {
        return [PSCustomObject]@{ Code = 'Unknown'; Label = 'No llegible'; IsFake = $false; TempExt = $defaultTempExt }
    } finally {
        if ($null -ne $fs) { $fs.Dispose() }
    }

    if ($read -eq 0) {
        return [PSCustomObject]@{ Code = 'Empty'; Label = 'Buit (0 B)'; IsFake = $true; TempExt = $defaultTempExt }
    }

    # 1. OLE2 Compound Binary (Word/Excel 97-2003, Word 95, Excel 5/95): D0 CF 11 E0 A1 B1 1A E1
    if ($read -ge 8 -and
        $buf[0] -eq 0xD0 -and $buf[1] -eq 0xCF -and $buf[2] -eq 0x11 -and $buf[3] -eq 0xE0 -and
        $buf[4] -eq 0xA1 -and $buf[5] -eq 0xB1 -and $buf[6] -eq 0x1A -and $buf[7] -eq 0xE1) {
        return [PSCustomObject]@{ Code = 'OLE2'; Label = 'OLE2'; IsFake = $false; TempExt = $defaultTempExt }
    }

    # 2. ZIP / OOXML (fitxer ja modern reanomenat a .doc/.xls): 50 4B 03 04
    if ($read -ge 4 -and $buf[0] -eq 0x50 -and $buf[1] -eq 0x4B -and
        (($buf[2] -eq 0x03 -and $buf[3] -eq 0x04) -or ($buf[2] -eq 0x05 -and $buf[3] -eq 0x06))) {
        $modernExt = if ($defaultTempExt -eq '.doc') { '.docx' } else { '.xlsx' }
        return [PSCustomObject]@{ Code = 'OOXML'; Label = 'Fals: OOXML/ZIP'; IsFake = $true; TempExt = $modernExt }
    }

    # 3. PDF reanomenat: %PDF-
    if ($read -ge 5 -and $buf[0] -eq 0x25 -and $buf[1] -eq 0x50 -and $buf[2] -eq 0x44 -and $buf[3] -eq 0x46 -and $buf[4] -eq 0x2D) {
        return [PSCustomObject]@{ Code = 'PDF'; Label = 'Fals: PDF'; IsFake = $true; TempExt = '.pdf' }
    }

    # 4. RTF: {\rtf
    if ($read -ge 5 -and $buf[0] -eq 0x7B -and $buf[1] -eq 0x5C -and $buf[2] -eq 0x72 -and $buf[3] -eq 0x74 -and $buf[4] -eq 0x66) {
        return [PSCustomObject]@{ Code = 'RTF'; Label = 'Fals: RTF'; IsFake = $true; TempExt = '.rtf' }
    }

    # 5. Formats binaris molt antics (Excel BIFF2/3/4 o Word 1.x/2.x)
    if ($defaultTempExt -eq '.xls' -and $read -ge 4 -and $buf[0] -eq 0x09 -and ($buf[1] -in @(0x00, 0x02, 0x04)) -and $buf[3] -eq 0x00) {
        return [PSCustomObject]@{ Code = 'LegacyBinary'; Label = 'Antic: BIFF2-4'; IsFake = $false; TempExt = '.xls' }
    }
    if ($defaultTempExt -eq '.doc' -and $read -ge 2 -and (($buf[0] -eq 0x9B -and $buf[1] -eq 0xA5) -or ($buf[0] -eq 0xDB -and $buf[1] -eq 0xA5))) {
        return [PSCustomObject]@{ Code = 'LegacyBinary'; Label = 'Antic: Word 1-2'; IsFake = $false; TempExt = '.doc' }
    }

    # 6. Inspecció de formats textuals (HTML, XML, Text/CSV), gestionant BOM UTF-8 / UTF-16
    $offset = 0
    $encoding = [System.Text.Encoding]::UTF8
    $isUtf16 = $false

    if ($read -ge 3 -and $buf[0] -eq 0xEF -and $buf[1] -eq 0xBB -and $buf[2] -eq 0xBF) {
        $offset = 3
    } elseif ($read -ge 2 -and $buf[0] -eq 0xFF -and $buf[1] -eq 0xFE) {
        $offset = 2
        $encoding = [System.Text.Encoding]::Unicode
        $isUtf16 = $true
    } elseif ($read -ge 2 -and $buf[0] -eq 0xFE -and $buf[1] -eq 0xFF) {
        $offset = 2
        $encoding = [System.Text.Encoding]::BigEndianUnicode
        $isUtf16 = $true
    }

    $textSample = ''
    try {
        $textSample = $encoding.GetString($buf, $offset, $read - $offset)
    } catch { }
    $trimmed = $textSample.TrimStart([char]0x00, [char]0x09, [char]0x0A, [char]0x0D, [char]0x20)

    if ($trimmed -match '^(?i)(<!doctype\s+html|<html\b|<table\b|<head\b|<meta\b|<body\b|<div\b|<style\b)' -or
        ($trimmed.StartsWith('<!--') -and $trimmed -match '(?i)<(html|table|head|meta)\b')) {
        return [PSCustomObject]@{ Code = 'HTML'; Label = 'Fals: HTML'; IsFake = $true; TempExt = '.htm' }
    }

    if ($trimmed -match '^(?i)(<\?xml\b|<workbook\b|<ss:workbook\b|<w:worddocument\b|<worddocument\b)') {
        return [PSCustomObject]@{ Code = 'XML'; Label = 'Fals: XML'; IsFake = $true; TempExt = '.xml' }
    }

    $suspiciousBytes = 0
    $sampleLen = $read - $offset
    if ($sampleLen -gt 0 -and -not $isUtf16) {
        for ($i = $offset; $i -lt $read; $i++) {
            $b = $buf[$i]
            if ($b -eq 0x00 -or ($b -lt 0x09) -or ($b -gt 0x0D -and $b -lt 0x20)) {
                $suspiciousBytes++
            }
        }
        if (($suspiciousBytes / $sampleLen) -lt 0.02) {
            $txtExt = if ($defaultTempExt -eq '.xls') { '.csv' } else { '.txt' }
            $txtLbl = if ($defaultTempExt -eq '.xls') { 'Fals: Text/CSV' } else { 'Fals: Text pla' }
            return [PSCustomObject]@{ Code = 'TextCSV'; Label = $txtLbl; IsFake = $true; TempExt = $txtExt }
        }
    } elseif ($isUtf16 -and $trimmed.Length -gt 0) {
        $txtExt = if ($defaultTempExt -eq '.xls') { '.csv' } else { '.txt' }
        $txtLbl = if ($defaultTempExt -eq '.xls') { 'Fals: Text/CSV' } else { 'Fals: Text pla' }
        return [PSCustomObject]@{ Code = 'TextCSV'; Label = $txtLbl; IsFake = $true; TempExt = $txtExt }
    }

    return [PSCustomObject]@{ Code = 'Unknown'; Label = 'Binari desconegut'; IsFake = $true; TempExt = $defaultTempExt }
}

function Get-ExtendedLongPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or $Path.Length -lt 248 -or $Path.StartsWith('\\?\')) {
        return $Path
    }
    if ($Path.StartsWith('\\')) {
        return '\\?\UNC\' + $Path.Substring(2)
    }
    return '\\?\' + $Path
}

function Copy-FileToDestination {
    param(
        [string]$TempSource,
        [string]$FinalDest
    )
    try {
        [System.IO.File]::Copy($TempSource, $FinalDest, $true)
    } catch [System.IO.PathTooLongException] {
        $longDest = Get-ExtendedLongPath $FinalDest
        [System.IO.File]::Copy($TempSource, $longDest, $true)
    }
}

function Test-IsPasswordError {
    param([System.Exception]$Ex)
    if ($null -eq $Ex) { return $false }
    if ($Ex.HResult -eq -2146822880) { return $true } # Word 0x800A1520
    return ($Ex.Message -match '(?i)(password|contrasenya|contraseña|encryp|xifrat|cifrado)')
}

function Test-IsFileBlockOrPolicyError {
    param([System.Exception]$Ex)
    if ($null -eq $Ex) { return $false }
    if ($Ex.HResult -in @(-2146822307, -2146823114)) { return $true }
    return ($Ex.Message -match '(?i)(file block|bloqueig de fitxers|bloqueo de archivos|trust center|centre de confian|centro de confian|protected view|vista protegida|registry policy|pol[ií]tica|directiva|blocked by|bloqueado por|bloquejat per|versió.*antiga|versión.*antigua|no es pot obrir.*registre)')
}

function Test-IsComDisconnected {
    param([System.Exception]$Ex)
    if ($null -eq $Ex) { return $false }
    return ($Ex.HResult -in @(-2147023174, -2147417848, -2147023170))
}

#endregion

#region Construcció de la GUI (Mode fàcil + Mode avançat)

$cfg = Load-Config

$form = New-Object System.Windows.Forms.Form
$form.Text          = 'Conversor DOC/XLS a DOCX/XLSX — Mode fàcil'
$form.Size          = New-Object System.Drawing.Size(560, 380)
$form.MinimumSize   = New-Object System.Drawing.Size(460, 320)
$form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.Font          = New-Object System.Drawing.Font('Segoe UI', 9.5)
$form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
$form.AllowDrop     = $true
$form.Padding       = New-Object System.Windows.Forms.Padding(12)

# ==============================================================================
# VISTA 1: MODE FÀCIL (per defecte)
# ==============================================================================
$easyLayout = New-Object System.Windows.Forms.TableLayoutPanel
$easyLayout.Dock        = [System.Windows.Forms.DockStyle]::Fill
$easyLayout.ColumnCount = 1
$easyLayout.RowCount    = 3
[void]$easyLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$easyLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$easyLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$easyLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

# --- Capçalera Mode fàcil ---
$easyHeader = New-Object System.Windows.Forms.TableLayoutPanel
$easyHeader.Dock        = [System.Windows.Forms.DockStyle]::Top
$easyHeader.AutoSize    = $true
$easyHeader.ColumnCount = 2
$easyHeader.RowCount    = 1
$easyHeader.Margin      = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
[void]$easyHeader.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$easyHeader.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$easyHeader.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

$lblEasyTitle = New-Object System.Windows.Forms.Label
$lblEasyTitle.Text      = 'Conversió ràpida a la mateixa carpeta'
$lblEasyTitle.Font      = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
$lblEasyTitle.AutoSize  = $true
$lblEasyTitle.Anchor    = [System.Windows.Forms.AnchorStyles]::Left

$btnToAdvanced = New-Object System.Windows.Forms.Button
$btnToAdvanced.Text     = 'Mode avançat'
$btnToAdvanced.AutoSize = $true
$btnToAdvanced.Padding  = New-Object System.Windows.Forms.Padding(8, 3, 8, 3)
$btnToAdvanced.Anchor   = [System.Windows.Forms.AnchorStyles]::Right

$easyHeader.Controls.Add($lblEasyTitle, 0, 0)
$easyHeader.Controls.Add($btnToAdvanced, 1, 0)
$easyLayout.Controls.Add($easyHeader, 0, 0)

# --- Zona central d'arrossegament (Drop Zone) ---
$dropZonePanel = New-Object System.Windows.Forms.Panel
$dropZonePanel.Dock      = [System.Windows.Forms.DockStyle]::Fill
$dropZonePanel.AllowDrop = $true
$dropZonePanel.BackColor = [System.Drawing.Color]::FromArgb(247, 250, 254)
$dropZonePanel.Cursor    = [System.Windows.Forms.Cursors]::Hand
$dropZonePanel.Margin    = New-Object System.Windows.Forms.Padding(0, 2, 0, 10)

$dropInnerLayout = New-Object System.Windows.Forms.TableLayoutPanel
$dropInnerLayout.Dock        = [System.Windows.Forms.DockStyle]::Fill
$dropInnerLayout.ColumnCount = 1
$dropInnerLayout.RowCount    = 3
$dropInnerLayout.BackColor   = [System.Drawing.Color]::Transparent
$dropInnerLayout.AllowDrop   = $true
$dropInnerLayout.Padding     = New-Object System.Windows.Forms.Padding(16, 56, 16, 12)
[void]$dropInnerLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$dropInnerLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$dropInnerLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$dropInnerLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))

$lblDropTitle = New-Object System.Windows.Forms.Label
$lblDropTitle.Text      = 'Arrossega aquí fitxers .doc / .xls o carpetes'
$lblDropTitle.Font      = New-Object System.Drawing.Font('Segoe UI', 11.5, [System.Drawing.FontStyle]::Bold)
$lblDropTitle.ForeColor = [System.Drawing.Color]::FromArgb(28, 78, 138)
$lblDropTitle.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
$lblDropTitle.Dock      = [System.Windows.Forms.DockStyle]::Top
$lblDropTitle.AutoSize  = $true
$lblDropTitle.AllowDrop = $true
$lblDropTitle.Cursor    = [System.Windows.Forms.Cursors]::Hand
$lblDropTitle.Margin    = New-Object System.Windows.Forms.Padding(0, 6, 0, 4)

$lblDropSub = New-Object System.Windows.Forms.Label
$lblDropSub.Text      = "Es convertiran automàticament a .docx / .xlsx a la mateixa carpeta`r`n(o fes clic aquí per seleccionar fitxers)"
$lblDropSub.Font      = New-Object System.Drawing.Font('Segoe UI', 9.0)
$lblDropSub.ForeColor = [System.Drawing.Color]::DimGray
$lblDropSub.TextAlign = [System.Drawing.ContentAlignment]::TopCenter
$lblDropSub.Dock      = [System.Windows.Forms.DockStyle]::Top
$lblDropSub.AutoSize  = $true
$lblDropSub.AllowDrop = $true
$lblDropSub.Cursor    = [System.Windows.Forms.Cursors]::Hand

$dropInnerLayout.Controls.Add($lblDropTitle, 0, 0)
$dropInnerLayout.Controls.Add($lblDropSub, 0, 1)
$dropZonePanel.Controls.Add($dropInnerLayout)
$easyLayout.Controls.Add($dropZonePanel, 0, 1)

# --- Peu Mode fàcil: progrés, estat i botons ràpids ---
$easyFooter = New-Object System.Windows.Forms.TableLayoutPanel
$easyFooter.Dock        = [System.Windows.Forms.DockStyle]::Fill
$easyFooter.AutoSize    = $true
$easyFooter.ColumnCount = 1
$easyFooter.RowCount    = 3
[void]$easyFooter.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))

$easyProgressBar = New-Object System.Windows.Forms.ProgressBar
$easyProgressBar.Dock   = [System.Windows.Forms.DockStyle]::Fill
$easyProgressBar.Height = 18
$easyProgressBar.Style  = [System.Windows.Forms.ProgressBarStyle]::Continuous

$lblEasyStatus = New-Object System.Windows.Forms.Label
$lblEasyStatus.Text     = 'Llest. Arrossega fitxers per iniciar la conversió.'
$lblEasyStatus.AutoSize = $true
$lblEasyStatus.Margin   = New-Object System.Windows.Forms.Padding(0, 5, 0, 4)

$easyButtonsBar = New-Object System.Windows.Forms.FlowLayoutPanel
$easyButtonsBar.Dock          = [System.Windows.Forms.DockStyle]::Fill
$easyButtonsBar.AutoSize      = $true
$easyButtonsBar.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
$easyButtonsBar.Margin        = New-Object System.Windows.Forms.Padding(0)

$btnEasyStop = New-Object System.Windows.Forms.Button
$btnEasyStop.Text     = 'Aturar'
$btnEasyStop.AutoSize = $true
$btnEasyStop.Padding  = New-Object System.Windows.Forms.Padding(10, 3, 10, 3)
$btnEasyStop.Enabled  = $false

$btnEasyOpenFolder = New-Object System.Windows.Forms.Button
$btnEasyOpenFolder.Text     = 'Obrir carpeta'
$btnEasyOpenFolder.AutoSize = $true
$btnEasyOpenFolder.Padding  = New-Object System.Windows.Forms.Padding(10, 3, 10, 3)
$btnEasyOpenFolder.Enabled  = $false

$easyButtonsBar.Controls.AddRange(@($btnEasyStop, $btnEasyOpenFolder))

$easyFooter.Controls.Add($easyProgressBar, 0, 0)
$easyFooter.Controls.Add($lblEasyStatus, 0, 1)
$easyFooter.Controls.Add($easyButtonsBar, 0, 2)
$easyLayout.Controls.Add($easyFooter, 0, 2)

# ==============================================================================
# VISTA 2: MODE AVANÇAT
# ==============================================================================
$rootLayout = New-Object System.Windows.Forms.TableLayoutPanel
$rootLayout.Dock        = [System.Windows.Forms.DockStyle]::Fill
$rootLayout.ColumnCount = 1
$rootLayout.RowCount    = 5
$rootLayout.Visible     = $false
[void]$rootLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$rootLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$rootLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$rootLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$rootLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$rootLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

# --- Fila 0: Barra superior ---
$topHeaderGrid = New-Object System.Windows.Forms.TableLayoutPanel
$topHeaderGrid.Dock        = [System.Windows.Forms.DockStyle]::Top
$topHeaderGrid.AutoSize    = $true
$topHeaderGrid.ColumnCount = 2
$topHeaderGrid.RowCount    = 1
$topHeaderGrid.Margin      = New-Object System.Windows.Forms.Padding(0, 0, 0, 6)
[void]$topHeaderGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$topHeaderGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$topHeaderGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

$topPanel = New-Object System.Windows.Forms.FlowLayoutPanel
$topPanel.Dock         = [System.Windows.Forms.DockStyle]::Top
$topPanel.AutoSize     = $true
$topPanel.WrapContents = $false
$topPanel.Margin       = New-Object System.Windows.Forms.Padding(0)

$btnAddFiles = New-Object System.Windows.Forms.Button
$btnAddFiles.Text     = 'Afegir fitxers...'
$btnAddFiles.AutoSize = $true
$btnAddFiles.Padding  = New-Object System.Windows.Forms.Padding(6, 3, 6, 3)

$btnAddFolder = New-Object System.Windows.Forms.Button
$btnAddFolder.Text     = 'Afegir carpeta...'
$btnAddFolder.AutoSize = $true
$btnAddFolder.Padding  = New-Object System.Windows.Forms.Padding(6, 3, 6, 3)

$btnRemoveSel = New-Object System.Windows.Forms.Button
$btnRemoveSel.Text     = 'Treure seleccionats'
$btnRemoveSel.AutoSize = $true
$btnRemoveSel.Padding  = New-Object System.Windows.Forms.Padding(6, 3, 6, 3)

$btnClear = New-Object System.Windows.Forms.Button
$btnClear.Text     = 'Netejar llista'
$btnClear.AutoSize = $true
$btnClear.Padding  = New-Object System.Windows.Forms.Padding(6, 3, 6, 3)

$chkSubfolders = New-Object System.Windows.Forms.CheckBox
$chkSubfolders.Text     = 'Incloure subcarpetes'
$chkSubfolders.AutoSize = $true
$chkSubfolders.Checked  = [bool]$cfg.IncludeSubfolders
$chkSubfolders.Margin   = New-Object System.Windows.Forms.Padding(12, 6, 3, 3)

$topPanel.Controls.AddRange(@($btnAddFiles, $btnAddFolder, $btnRemoveSel, $btnClear, $chkSubfolders))

$btnToEasy = New-Object System.Windows.Forms.Button
$btnToEasy.Text     = 'Mode fàcil'
$btnToEasy.AutoSize = $true
$btnToEasy.Padding  = New-Object System.Windows.Forms.Padding(8, 3, 8, 3)
$btnToEasy.Anchor   = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right

$topHeaderGrid.Controls.Add($topPanel, 0, 0)
$topHeaderGrid.Controls.Add($btnToEasy, 1, 0)
$rootLayout.Controls.Add($topHeaderGrid, 0, 0)

# --- Fila 1: Llista de fitxers + avís Drag & Drop ---
$listContainer = New-Object System.Windows.Forms.TableLayoutPanel
$listContainer.Dock        = [System.Windows.Forms.DockStyle]::Fill
$listContainer.ColumnCount = 1
$listContainer.RowCount    = 2
[void]$listContainer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$listContainer.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$listContainer.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))

$lblHint = New-Object System.Windows.Forms.Label
$lblHint.Text      = 'Arrossega fitxers .doc / .xls o carpetes aquí (Supr treu seleccionats). La conversió treballa en carpeta temporal curta.'
$lblHint.AutoSize  = $true
$lblHint.ForeColor = [System.Drawing.Color]::DimGray
$lblHint.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 0, 4)

$listView = New-Object System.Windows.Forms.ListView
$listView.Dock          = [System.Windows.Forms.DockStyle]::Fill
$listView.View          = [System.Windows.Forms.View]::Details
$listView.FullRowSelect = $true
$listView.GridLines     = $true
$listView.MultiSelect   = $true
$listView.HideSelection = $false
$listView.AllowDrop     = $true

$colFile   = $listView.Columns.Add('Fitxer', 220)
$colType   = $listView.Columns.Add('Ext.', 55)
$colReal   = $listView.Columns.Add('Format real', 165)
$colFolder = $listView.Columns.Add('Carpeta origen', 260)
$colStatus = $listView.Columns.Add('Estat', 240)

$listContainer.Controls.Add($lblHint, 0, 0)
$listContainer.Controls.Add($listView, 0, 1)
$rootLayout.Controls.Add($listContainer, 0, 1)

# --- Fila 2: Opcions de destí i conversió ---
$grpOptions = New-Object System.Windows.Forms.GroupBox
$grpOptions.Text     = 'Destí i opcions de conversió'
$grpOptions.Dock     = [System.Windows.Forms.DockStyle]::Fill
$grpOptions.AutoSize = $true
$grpOptions.Padding  = New-Object System.Windows.Forms.Padding(10, 6, 10, 8)
$grpOptions.Margin   = New-Object System.Windows.Forms.Padding(0, 8, 0, 6)

$optGrid = New-Object System.Windows.Forms.TableLayoutPanel
$optGrid.Dock        = [System.Windows.Forms.DockStyle]::Fill
$optGrid.AutoSize    = $true
$optGrid.ColumnCount = 3
$optGrid.RowCount    = 4
[void]$optGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$optGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$optGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$optGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$optGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$optGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$optGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

$rbSameFolder = New-Object System.Windows.Forms.RadioButton
$rbSameFolder.Text     = 'Desar a la mateixa carpeta que cada fitxer original'
$rbSameFolder.AutoSize = $true
$rbSameFolder.Checked  = ($cfg.OutputMode -ne 'CommonFolder')
$optGrid.Controls.Add($rbSameFolder, 0, 0)
$optGrid.SetColumnSpan($rbSameFolder, 3)

$rbCommonFolder = New-Object System.Windows.Forms.RadioButton
$rbCommonFolder.Text     = 'Desar en una carpeta en comú:'
$rbCommonFolder.AutoSize = $true
$rbCommonFolder.Checked  = ($cfg.OutputMode -eq 'CommonFolder')
$rbCommonFolder.Anchor   = [System.Windows.Forms.AnchorStyles]::Left

$txtCommonFolder = New-Object System.Windows.Forms.TextBox
$txtCommonFolder.Dock   = [System.Windows.Forms.DockStyle]::Fill
$txtCommonFolder.Text   = $cfg.CommonFolder
$txtCommonFolder.Margin = New-Object System.Windows.Forms.Padding(6, 4, 6, 4)

$btnBrowseCommon = New-Object System.Windows.Forms.Button
$btnBrowseCommon.Text     = 'Examinar...'
$btnBrowseCommon.AutoSize = $true
$btnBrowseCommon.Padding  = New-Object System.Windows.Forms.Padding(6, 2, 6, 2)

$optGrid.Controls.Add($rbCommonFolder, 0, 1)
$optGrid.Controls.Add($txtCommonFolder, 1, 1)
$optGrid.Controls.Add($btnBrowseCommon, 2, 1)

$checksPanel = New-Object System.Windows.Forms.FlowLayoutPanel
$checksPanel.Dock         = [System.Windows.Forms.DockStyle]::Fill
$checksPanel.AutoSize     = $true
$checksPanel.WrapContents = $true
$checksPanel.Margin       = New-Object System.Windows.Forms.Padding(0, 6, 0, 0)

$chkOverwrite = New-Object System.Windows.Forms.CheckBox
$chkOverwrite.Text     = 'Sobreescriure fitxers .docx / .xlsx existents'
$chkOverwrite.AutoSize = $true
$chkOverwrite.Checked  = [bool]$cfg.Overwrite
$chkOverwrite.Margin   = New-Object System.Windows.Forms.Padding(0, 3, 20, 0)

$chkUnblockMotW = New-Object System.Windows.Forms.CheckBox
$chkUnblockMotW.Text     = 'Desbloquejar Mark of the Web (Zone.Identifier) només a la còpia temporal'
$chkUnblockMotW.AutoSize = $true
$chkUnblockMotW.Checked  = [bool]$cfg.UnblockMotW
$chkUnblockMotW.Margin   = New-Object System.Windows.Forms.Padding(0, 3, 20, 0)

$chkErrorLog = New-Object System.Windows.Forms.CheckBox
$chkErrorLog.Text     = 'Generar log local si hi ha errors'
$chkErrorLog.AutoSize = $true
$chkErrorLog.Checked  = [bool]$cfg.EnableErrorLog
$chkErrorLog.Margin   = New-Object System.Windows.Forms.Padding(0, 3, 0, 0)

$checksPanel.Controls.AddRange(@($chkOverwrite, $chkUnblockMotW, $chkErrorLog))
$optGrid.Controls.Add($checksPanel, 0, 2)
$optGrid.SetColumnSpan($checksPanel, 3)

$enginePanel = New-Object System.Windows.Forms.FlowLayoutPanel
$enginePanel.Dock         = [System.Windows.Forms.DockStyle]::Fill
$enginePanel.AutoSize     = $true
$enginePanel.WrapContents = $true
$enginePanel.Margin       = New-Object System.Windows.Forms.Padding(0, 6, 0, 0)

$lblEngine = New-Object System.Windows.Forms.Label
$lblEngine.Text     = 'Motor de conversió:'
$lblEngine.AutoSize = $true
$lblEngine.Margin   = New-Object System.Windows.Forms.Padding(0, 6, 6, 0)

$cmbEngine = New-Object System.Windows.Forms.ComboBox
$cmbEngine.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$cmbEngine.Width         = 440
$cmbEngine.DropDownWidth = 440
[void]$cmbEngine.Items.Add('Automàtic (CLI OLE2 -> Office COM -> LibreOffice)')
[void]$cmbEngine.Items.Add('Només Office CLI (wordconv / excelcnv)')
[void]$cmbEngine.Items.Add('Només Microsoft Office (COM)')
[void]$cmbEngine.Items.Add('Només LibreOffice (Headless)')
switch ($cfg.Engine) {
    'OfficeCLI'   { $cmbEngine.SelectedIndex = 1 }
    'Office'      { $cmbEngine.SelectedIndex = 2 }
    'LibreOffice' { $cmbEngine.SelectedIndex = 3 }
    default       { $cmbEngine.SelectedIndex = 0 }
}

$lblDetectedTools = New-Object System.Windows.Forms.Label
$lblDetectedTools.Text      = Get-DetectedToolsSummary
$lblDetectedTools.AutoSize  = $true
$lblDetectedTools.ForeColor = [System.Drawing.Color]::DimGray
$lblDetectedTools.Margin    = New-Object System.Windows.Forms.Padding(10, 6, 0, 0)

$enginePanel.Controls.AddRange(@($lblEngine, $cmbEngine, $lblDetectedTools))
$optGrid.Controls.Add($enginePanel, 0, 3)
$optGrid.SetColumnSpan($enginePanel, 3)

$grpOptions.Controls.Add($optGrid)
$rootLayout.Controls.Add($grpOptions, 0, 2)

# --- Fila 3: Progrés i estat ---
$progressPanel = New-Object System.Windows.Forms.TableLayoutPanel
$progressPanel.Dock        = [System.Windows.Forms.DockStyle]::Fill
$progressPanel.AutoSize    = $true
$progressPanel.ColumnCount = 1
$progressPanel.RowCount    = 2
[void]$progressPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))

$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Dock   = [System.Windows.Forms.DockStyle]::Fill
$progressBar.Height = 20
$progressBar.Style  = [System.Windows.Forms.ProgressBarStyle]::Continuous

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text     = 'Llest. 0 fitxer(s) a la cua.'
$lblStatus.AutoSize = $true
$lblStatus.Margin   = New-Object System.Windows.Forms.Padding(0, 4, 0, 4)

$progressPanel.Controls.Add($progressBar, 0, 0)
$progressPanel.Controls.Add($lblStatus, 0, 1)
$rootLayout.Controls.Add($progressPanel, 0, 3)

# --- Fila 4: Botons d'acció ---
$bottomPanel = New-Object System.Windows.Forms.FlowLayoutPanel
$bottomPanel.Dock          = [System.Windows.Forms.DockStyle]::Fill
$bottomPanel.AutoSize      = $true
$bottomPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
$bottomPanel.Margin        = New-Object System.Windows.Forms.Padding(0, 4, 0, 0)

$btnConvert = New-Object System.Windows.Forms.Button
$btnConvert.Text     = 'Convertir'
$btnConvert.AutoSize = $true
$btnConvert.Padding  = New-Object System.Windows.Forms.Padding(18, 5, 18, 5)
$btnConvert.Font     = New-Object System.Drawing.Font($form.Font, [System.Drawing.FontStyle]::Bold)

$btnStop = New-Object System.Windows.Forms.Button
$btnStop.Text     = 'Aturar'
$btnStop.AutoSize = $true
$btnStop.Padding  = New-Object System.Windows.Forms.Padding(12, 5, 12, 5)
$btnStop.Enabled  = $false

$btnOpenDest = New-Object System.Windows.Forms.Button
$btnOpenDest.Text     = 'Obrir carpeta destí'
$btnOpenDest.AutoSize = $true
$btnOpenDest.Padding  = New-Object System.Windows.Forms.Padding(10, 5, 10, 5)

$bottomPanel.Controls.AddRange(@($btnConvert, $btnStop, $btnOpenDest))
$rootLayout.Controls.Add($bottomPanel, 0, 4)

$form.Controls.Add($easyLayout)
$form.Controls.Add($rootLayout)

#endregion

#region Funcions d'interfície, canvi de mode i gestió de llista

function Keep-FormWithinScreen {
    $wa = [System.Windows.Forms.Screen]::FromControl($form).WorkingArea
    $newX = $form.Left
    $newY = $form.Top
    if ($newX + $form.Width -gt $wa.Right)  { $newX = [Math]::Max($wa.Left, $wa.Right - $form.Width) }
    if ($newY + $form.Height -gt $wa.Bottom) { $newY = [Math]::Max($wa.Top, $wa.Bottom - $form.Height) }
    $form.Location = New-Object System.Drawing.Point($newX, $newY)
}

function Set-UiMode {
    param([ValidateSet('Easy', 'Advanced')][string]$Mode)
    if ($script:IsConverting) { return }

    $script:CurrentMode = $Mode
    $form.SuspendLayout()
    try {
        if ($Mode -eq 'Easy') {
            $rootLayout.Visible = $false
            $easyLayout.Visible = $true
            $form.MinimumSize   = New-Object System.Drawing.Size(460, 320)
            $form.Size          = New-Object System.Drawing.Size(560, 380)
            $form.Text          = 'Conversor DOC/XLS a DOCX/XLSX — Mode fàcil'
            $dropZonePanel.Invalidate()
        } else {
            $easyLayout.Visible = $false
            $form.MinimumSize   = New-Object System.Drawing.Size(800, 550)
            $form.Size          = New-Object System.Drawing.Size(1000, 670)
            $rootLayout.Visible = $true
            $form.Text          = 'Conversor DOC/XLS a DOCX/XLSX — Mode avançat'
            Update-OutputControlsState
            Resize-EngineComboBox
            Resize-ListColumns
            Update-FileCounter
        }
    } finally {
        $form.ResumeLayout($true)
    }
    if ($Mode -eq 'Advanced') {
        $rootLayout.PerformLayout()
    }
    Keep-FormWithinScreen
}

function Update-OutputControlsState {
    $isCommon = $rbCommonFolder.Checked -and (-not $script:IsConverting)
    $txtCommonFolder.Enabled = $isCommon
    $btnBrowseCommon.Enabled = $isCommon
}

function Update-FileCounter {
    if (-not $script:IsConverting) {
        $count = $listView.Items.Count
        $lblStatus.Text = "Llest. $count fitxer(s) a la cua."
    }
}

function Resize-EngineComboBox {
    $maxTextWidth = 0
    foreach ($entry in $cmbEngine.Items) {
        $sz = [System.Windows.Forms.TextRenderer]::MeasureText([string]$entry, $cmbEngine.Font)
        if ($sz.Width -gt $maxTextWidth) {
            $maxTextWidth = $sz.Width
        }
    }
    $arrowWidth  = [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth
    $targetWidth = [Math]::Max(440, $maxTextWidth + $arrowWidth + 28)
    $cmbEngine.Width         = $targetWidth
    $cmbEngine.DropDownWidth = $targetWidth
}

function Resize-ListColumns {
    $w = [Math]::Max(500, $listView.ClientSize.Width - 4)
    $colFile.Width   = [int]($w * 0.23)
    $colType.Width   = [int]($w * 0.06)
    $colReal.Width   = [int]($w * 0.16)
    $colFolder.Width = [int]($w * 0.27)
    $colStatus.Width = [int]($w * 0.28)
}

function Find-QueueItemByPath {
    param([string]$FilePath)
    foreach ($item in $listView.Items) {
        if ([string]::Equals([string]$item.Tag.Path, $FilePath, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $item
        }
    }
    return $null
}

function Add-PathsToQueue {
    param([string[]]$Paths)

    if (-not $Paths -or $Paths.Count -eq 0) { return 0 }

    $searchOption = if ($chkSubfolders.Checked) {
        [System.IO.SearchOption]::AllDirectories
    } else {
        [System.IO.SearchOption]::TopDirectoryOnly
    }

    $added     = 0
    $fakeFound = 0
    $motwFound = 0

    $listView.BeginUpdate()
    try {
        foreach ($rawPath in $Paths) {
            if ([string]::IsNullOrWhiteSpace($rawPath)) { continue }
            if (-not (Test-Path -LiteralPath $rawPath)) { continue }

            $itemInfo = Get-Item -LiteralPath $rawPath -ErrorAction SilentlyContinue
            if ($null -eq $itemInfo) { continue }

            $filesToProcess = @()
            if ($itemInfo.PSIsContainer) {
                try {
                    $filesToProcess = [System.IO.Directory]::GetFiles($itemInfo.FullName, '*.*', $searchOption)
                } catch {
                    $gciParams = @{ LiteralPath = $itemInfo.FullName; File = $true; ErrorAction = 'SilentlyContinue' }
                    if ($chkSubfolders.Checked) { $gciParams['Recurse'] = $true }
                    $filesToProcess = @(Get-ChildItem @gciParams | Select-Object -ExpandProperty FullName)
                }
            } else {
                $filesToProcess = @($itemInfo.FullName)
            }

            foreach ($filePath in $filesToProcess) {
                $fileName = [System.IO.Path]::GetFileName($filePath)
                if ($fileName.StartsWith('~$')) { continue }

                $ext = [System.IO.Path]::GetExtension($filePath).ToLowerInvariant()
                if ($ext -notin @('.doc', '.xls')) { continue }

                if ($script:AddedPaths.Add($filePath)) {
                    $dir        = [System.IO.Path]::GetDirectoryName($filePath)
                    $type       = $ext.TrimStart('.').ToUpperInvariant()
                    $realFormat = Get-FileRealFormat -Path $filePath -DeclaredExt $ext
                    $hasMotW    = Test-HasMotW -Path $filePath

                    if ($realFormat.IsFake) { $fakeFound++ }
                    if ($hasMotW) { $motwFound++ }

                    $realLabel = $realFormat.Label
                    if ($hasMotW) { $realLabel += ' [MotW]' }

                    $lvi = New-Object System.Windows.Forms.ListViewItem($fileName)
                    $lvi.Tag = [PSCustomObject]@{
                        Path       = $filePath
                        Ext        = $ext
                        RealFormat = $realFormat
                        HasMotW    = $hasMotW
                        Done       = $false
                    }
                    [void]$lvi.SubItems.Add($type)
                    [void]$lvi.SubItems.Add($realLabel)
                    [void]$lvi.SubItems.Add($dir)
                    [void]$lvi.SubItems.Add('Pendent')
                    [void]$listView.Items.Add($lvi)
                    $added++
                } elseif ($script:CurrentMode -eq 'Easy') {
                    # Si es torna a arrossegar un fitxer ja processat en Mode fàcil, es torna a encuar
                    $existing = Find-QueueItemByPath -FilePath $filePath
                    if ($null -ne $existing -and $existing.Tag.Done) {
                        $existing.Tag.Done         = $false
                        $existing.SubItems[4].Text = 'Pendent'
                        $existing.ForeColor        = [System.Drawing.SystemColors]::WindowText
                        $added++
                    }
                }
            }
        }
    } finally {
        $listView.EndUpdate()
    }

    Update-FileCounter
    if ($added -gt 0) {
        $notes = @()
        if ($fakeFound -gt 0) { $notes += "$fakeFound fals(os)" }
        if ($motwFound -gt 0) { $notes += "$motwFound amb MotW" }
        $extra = if ($notes.Count -gt 0) { " ($($notes -join ', '))" } else { '' }
        $lblStatus.Text = "S'han afegit $added fitxer(s)$extra. Total a la cua: $($listView.Items.Count)."
    }

    return $added
}

function Remove-SelectedItems {
    if ($script:IsConverting -or $listView.SelectedItems.Count -eq 0) { return }
    $listView.BeginUpdate()
    try {
        foreach ($item in @($listView.SelectedItems)) {
            [void]$script:AddedPaths.Remove([string]$item.Tag.Path)
            $listView.Items.Remove($item)
        }
    } finally {
        $listView.EndUpdate()
    }
    Update-FileCounter
}

function Set-UiBusy {
    param([bool]$Busy)
    $script:IsConverting    = $Busy
    $btnAddFiles.Enabled    = -not $Busy
    $btnAddFolder.Enabled   = -not $Busy
    $btnRemoveSel.Enabled   = -not $Busy
    $btnClear.Enabled       = -not $Busy
    $chkSubfolders.Enabled  = -not $Busy
    $rbSameFolder.Enabled   = -not $Busy
    $rbCommonFolder.Enabled = -not $Busy
    $chkOverwrite.Enabled   = -not $Busy
    $chkUnblockMotW.Enabled = -not $Busy
    $chkErrorLog.Enabled    = -not $Busy
    $cmbEngine.Enabled      = -not $Busy
    $btnConvert.Enabled     = -not $Busy
    $btnStop.Enabled        = $Busy

    $btnToAdvanced.Enabled  = -not $Busy
    $btnToEasy.Enabled      = -not $Busy
    $btnEasyStop.Enabled    = $Busy
    if (-not $Busy -and $script:LastEasyDestDir -and (Test-Path -LiteralPath $script:LastEasyDestDir)) {
        $btnEasyOpenFolder.Enabled = $true
    } elseif ($Busy) {
        $btnEasyOpenFolder.Enabled = $false
    }

    Update-OutputControlsState
}

function Get-SelectedEngineKey {
    switch ($cmbEngine.SelectedIndex) {
        1 { return 'OfficeCLI' }
        2 { return 'Office' }
        3 { return 'LibreOffice' }
        default { return 'Auto' }
    }
}

function Save-CurrentConfig {
    Save-Config -ConfigData @{
        OutputMode        = if ($rbCommonFolder.Checked) { 'CommonFolder' } else { 'SameFolder' }
        CommonFolder      = $txtCommonFolder.Text.Trim()
        Overwrite         = $chkOverwrite.Checked
        IncludeSubfolders = $chkSubfolders.Checked
        UnblockMotW       = $chkUnblockMotW.Checked
        EnableErrorLog    = $chkErrorLog.Checked
        Engine            = (Get-SelectedEngineKey)
    }
}

#endregion

#region Motors de conversió (Office CLI + Office COM + LibreOffice Headless)

function Convert-TempFileWithOfficeCli {
    param(
        [string]$ToolPath,
        [string]$DeclaredExt,
        [string]$TempInputPath,
        [string]$TempOutputPath,
        [int]$TimeoutSeconds = 90
    )

    if (Test-Path -LiteralPath $TempOutputPath) {
        Remove-Item -LiteralPath $TempOutputPath -Force -ErrorAction SilentlyContinue
    }

    $argList = if ($DeclaredExt -eq '.doc') {
        @('-oice', '-nme', $TempInputPath, $TempOutputPath)
    } else {
        @('-oice', $TempInputPath, $TempOutputPath)
    }

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName        = $ToolPath
    $psi.Arguments       = (($argList | ForEach-Object {
        if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ }
    }) -join ' ')
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow  = $true
    $psi.WindowStyle     = [System.Diagnostics.ProcessWindowStyle]::Hidden

    $proc = [System.Diagnostics.Process]::Start($psi)
    $sw   = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        while (-not $proc.WaitForExit(100)) {
            [System.Windows.Forms.Application]::DoEvents()
            if ($script:CancelRequested) {
                try { $proc.Kill() } catch { }
                throw "Cancel·lat per l'usuari."
            }
            if ($sw.Elapsed.TotalSeconds -ge $TimeoutSeconds) {
                try { $proc.Kill() } catch { }
                throw "Temps excedit (${TimeoutSeconds}s) a $([System.IO.Path]::GetFileName($ToolPath))."
            }
        }

        if (-not (Test-IsValidOoxmlFile -Path $TempOutputPath)) {
            throw "$([System.IO.Path]::GetFileName($ToolPath)) no ha generat un fitxer vàlid (codi $($proc.ExitCode))."
        }
    } finally {
        $sw.Stop()
        if ($null -ne $proc) { $proc.Dispose() }
    }
}

function Invoke-LibreOfficeAttempt {
    param(
        [string]$SofficePath,
        [string]$ProfileDir,
        [string]$TempInputPath,
        [string]$OutDir,
        [string]$TargetFormat,
        [string]$InFilter,
        [int]$TimeoutSeconds = 120
    )

    $profileUri = 'file:///' + ($ProfileDir.TrimEnd('\') -replace '\\', '/')
    $argList = [System.Collections.Generic.List[string]]::new()
    $argList.Add("-env:UserInstallation=$profileUri")
    $argList.Add('--headless')
    $argList.Add('--nologo')
    $argList.Add('--nodefault')
    $argList.Add('--nofirststartwizard')
    if (-not [string]::IsNullOrWhiteSpace($InFilter)) {
        $argList.Add("--infilter=$InFilter")
    }
    $argList.Add('--convert-to')
    $argList.Add($TargetFormat)
    $argList.Add('--outdir')
    $argList.Add($OutDir.TrimEnd('\'))
    $argList.Add($TempInputPath)

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName              = $SofficePath
    $psi.Arguments             = (($argList | ForEach-Object { '"' + ($_ -replace '"', '\"') + '"' }) -join ' ')
    $psi.UseShellExecute       = $false
    $psi.CreateNoWindow        = $true
    $psi.RedirectStandardError = $true

    $proc    = [System.Diagnostics.Process]::Start($psi)
    $errTask = $proc.StandardError.ReadToEndAsync()
    $sw      = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        while (-not $proc.WaitForExit(100)) {
            [System.Windows.Forms.Application]::DoEvents()
            if ($script:CancelRequested) {
                try { $proc.Kill() } catch { }
                throw "Cancel·lat per l'usuari."
            }
            if ($sw.Elapsed.TotalSeconds -ge $TimeoutSeconds) {
                try { $proc.Kill() } catch { }
                throw "Temps excedit (${TimeoutSeconds}s) a LibreOffice."
            }
        }

        $stderr = ''
        try {
            if ($errTask.Wait(2000)) { $stderr = $errTask.Result.Trim() }
        } catch { }

        $expected = Join-Path $OutDir ([System.IO.Path]::GetFileNameWithoutExtension($TempInputPath) + '.' + $TargetFormat)
        return [PSCustomObject]@{
            Success    = (Test-IsValidOoxmlFile -Path $expected)
            OutputPath = $expected
            ExitCode   = $proc.ExitCode
            StdErr     = $stderr
        }
    } finally {
        $sw.Stop()
        if ($null -ne $proc) { $proc.Dispose() }
    }
}

function Convert-TempFileWithLibreOffice {
    param(
        [string]$SofficePath,
        [string]$ProfileDir,
        [string]$TempInputPath,
        [string]$TempOutputPath,
        [string]$DeclaredExt,
        [string]$RealFormatCode,
        [string]$TargetFormat
    )

    $loOutDir = Join-Path ([System.IO.Path]::GetDirectoryName($TempOutputPath)) 'lo'
    if (Test-Path -LiteralPath $loOutDir) {
        Remove-Item -LiteralPath $loOutDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    [void][System.IO.Directory]::CreateDirectory($loOutDir)

    $inFilters = @('')
    if ($DeclaredExt -eq '.xls') {
        switch ($RealFormatCode) {
            'HTML'    { $inFilters = @('HTML (StarCalc)', 'calc_HTML_WebQuery', '') }
            'TextCSV' { $inFilters = @('Text - txt - csv (StarCalc)', '') }
            default   { $inFilters = @('') }
        }
    }

    $lastResult = $null
    try {
        foreach ($flt in $inFilters) {
            $lastResult = Invoke-LibreOfficeAttempt `
                -SofficePath   $SofficePath `
                -ProfileDir    $ProfileDir `
                -TempInputPath $TempInputPath `
                -OutDir        $loOutDir `
                -TargetFormat  $TargetFormat `
                -InFilter      $flt

            if ($lastResult.Success) {
                [System.IO.File]::Copy($lastResult.OutputPath, $TempOutputPath, $true)
                return
            }
        }

        $detail = if ($lastResult -and $lastResult.StdErr) { $lastResult.StdErr } elseif ($lastResult) { "Codi $($lastResult.ExitCode)" } else { 'Error desconegut' }
        throw "LibreOffice no ha generat el fitxer ($detail)"
    } finally {
        if (Test-Path -LiteralPath $loOutDir) {
            Remove-Item -LiteralPath $loOutDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Start-ConversionBatch {
    param([switch]$OnlyPending)

    if ($listView.Items.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            'Afegeix almenys un fitxer .doc o .xls abans de convertir.',
            'Llista buida',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
        return
    }

    $isEasyMode = ($script:CurrentMode -eq 'Easy')
    $useCommon  = (-not $isEasyMode) -and $rbCommonFolder.Checked
    $commonDir  = $txtCommonFolder.Text.Trim()

    if ($useCommon) {
        if ([string]::IsNullOrWhiteSpace($commonDir)) {
            [System.Windows.Forms.MessageBox]::Show(
                'Indica una carpeta en comú per desar els fitxers convertits.',
                'Carpeta destí no definida',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }
        if (-not (Test-Path -LiteralPath $commonDir)) {
            $res = [System.Windows.Forms.MessageBox]::Show(
                "La carpeta no existeix:`r`n$commonDir`r`n`r`nVols crear-la ara?",
                'Crear carpeta destí',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question
            )
            if ($res -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            try {
                [void][System.IO.Directory]::CreateDirectory($commonDir)
            } catch {
                [System.Windows.Forms.MessageBox]::Show(
                    "No s'ha pogut crear la carpeta:`r`n$($_.Exception.Message)",
                    'Error',
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Error
                ) | Out-Null
                return
            }
        }
    }

    if (-not $isEasyMode) {
        Save-CurrentConfig
    }

    # En Mode fàcil es fa servir sempre el motor automàtic; en Mode avançat el seleccionat
    $engineMode   = if ($isEasyMode) { 'Auto' } else { Get-SelectedEngineKey }
    $wordConvPath = Find-OfficeCliTool -ToolName 'wordconv.exe'
    $excelCnvPath = Find-OfficeCliTool -ToolName 'excelcnv.exe'
    $sofficePath  = Find-LibreOfficePath

    if ($engineMode -eq 'LibreOffice' -and -not $sofficePath) {
        [System.Windows.Forms.MessageBox]::Show(
            "No s'ha trobat LibreOffice (soffice.exe) al sistema.",
            'Motor no disponible',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
        return
    }

    if ($engineMode -eq 'OfficeCLI' -and (-not $wordConvPath) -and (-not $excelCnvPath)) {
        [System.Windows.Forms.MessageBox]::Show(
            "No s'han trobat wordconv.exe ni excelcnv.exe a les carpetes d'Office.",
            'Motor no disponible',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
        return
    }

    # Si en Mode avançat tots els fitxers ja estaven processats, es reinicia l'estat per tornar-los a convertir
    if (-not $OnlyPending) {
        $hasPending = $false
        foreach ($it in $listView.Items) {
            if (-not $it.Tag.Done) { $hasPending = $true; break }
        }
        if (-not $hasPending) {
            foreach ($it in $listView.Items) {
                $it.Tag.Done         = $false
                $it.SubItems[4].Text = 'Pendent'
                $it.ForeColor        = [System.Drawing.SystemColors]::WindowText
            }
        }
    }

    $script:CancelRequested  = $false
    $lblEasyStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
    Set-UiBusy -Busy $true

    $okCount         = 0
    $cliCount        = 0
    $comCount        = 0
    $loCount         = 0
    $skipCount       = 0
    $errCount        = 0
    $processed       = 0
    $lastErrorMsg    = ''
    $errorLogEntries = New-Object 'System.Collections.Generic.List[object]'

    $pendingTotal = 0
    foreach ($it in $listView.Items) {
        if (-not $it.Tag.Done) { $pendingTotal++ }
    }
    if ($pendingTotal -lt 1) { $pendingTotal = 1 }

    $progressBar.Minimum     = 0
    $progressBar.Maximum     = $pendingTotal
    $progressBar.Value       = 0
    $easyProgressBar.Minimum = 0
    $easyProgressBar.Maximum = $pendingTotal
    $easyProgressBar.Value   = 0

    $batchId       = [Guid]::NewGuid().ToString('N').Substring(0, 4)
    $batchTempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "oc_$batchId"
    $workDir       = Join-Path $batchTempRoot 'w'
    $loProfileDir  = Join-Path $batchTempRoot 'lp'
    [void][System.IO.Directory]::CreateDirectory($workDir)
    [void][System.IO.Directory]::CreateDirectory($loProfileDir)

    $wordApp        = $null
    $excelApp       = $null
    $wordComFailed  = ($engineMode -in @('OfficeCLI', 'LibreOffice'))
    $excelComFailed = ($engineMode -in @('OfficeCLI', 'LibreOffice'))

    try {
        for ($i = 0; $i -lt $listView.Items.Count; $i++) {
            [System.Windows.Forms.Application]::DoEvents()
            if ($script:CancelRequested) {
                break
            }

            $item = $listView.Items[$i]
            $meta = $item.Tag
            if ($meta.Done) { continue }

            # Recalcula el total pendent per si s'han arrossegat més fitxers mentre convertia
            $remPending = 0
            for ($j = $i; $j -lt $listView.Items.Count; $j++) {
                if (-not $listView.Items[$j].Tag.Done) { $remPending++ }
            }
            $dynTotal = [Math]::Max(1, $processed + $remPending)
            if ($progressBar.Maximum -ne $dynTotal)     { $progressBar.Maximum     = $dynTotal }
            if ($easyProgressBar.Maximum -ne $dynTotal) { $easyProgressBar.Maximum = $dynTotal }

            $srcPath    = [string]$meta.Path
            $ext        = [string]$meta.Ext
            $realFormat = $meta.RealFormat
            $baseName   = [System.IO.Path]::GetFileNameWithoutExtension($srcPath)
            $srcDir     = [System.IO.Path]::GetDirectoryName($srcPath)
            $destDir    = if ($useCommon) { $commonDir } else { $srcDir }

            $targetFormat = if ($ext -eq '.doc') { 'docx' } else { 'xlsx' }
            $destPath     = Join-Path $destDir ($baseName + '.' + $targetFormat)

            $attemptTrace = [System.Collections.Generic.List[string]]::new()
            $motwRemoved  = $false

            $item.EnsureVisible()
            $stepMsg = "Processant ($($processed + 1)/$dynTotal): $([System.IO.Path]::GetFileName($srcPath))"
            $lblStatus.Text     = $stepMsg
            $lblEasyStatus.Text = $stepMsg

            if (-not (Test-Path -LiteralPath $srcPath)) {
                $lastErrorMsg          = 'Fitxer no trobat'
                $item.SubItems[4].Text = "Error: $lastErrorMsg"
                $item.ForeColor        = [System.Drawing.Color]::DarkRed
                if ($chkErrorLog.Checked) {
                    $errorLogEntries.Add((New-ErrorLogEntry -SourcePath $srcPath -DeclaredExt $ext -RealFormat $realFormat -HasMotW ([bool]$meta.HasMotW) -MotWRemoved $false -DestPath $destPath -Attempts $attemptTrace -FinalError $lastErrorMsg))
                }
                $meta.Done             = $true
                $errCount++
                $processed++
                $progressBar.Value     = [Math]::Min($processed, $progressBar.Maximum)
                $easyProgressBar.Value = [Math]::Min($processed, $easyProgressBar.Maximum)
                continue
            }

            if ($realFormat.Code -eq 'Empty') {
                $lastErrorMsg          = 'Fitxer buit (0 bytes)'
                $item.SubItems[4].Text = "Error: $lastErrorMsg"
                $item.ForeColor        = [System.Drawing.Color]::DarkRed
                if ($chkErrorLog.Checked) {
                    $errorLogEntries.Add((New-ErrorLogEntry -SourcePath $srcPath -DeclaredExt $ext -RealFormat $realFormat -HasMotW ([bool]$meta.HasMotW) -MotWRemoved $false -DestPath $destPath -Attempts $attemptTrace -FinalError $lastErrorMsg))
                }
                $meta.Done             = $true
                $errCount++
                $processed++
                $progressBar.Value     = [Math]::Min($processed, $progressBar.Maximum)
                $easyProgressBar.Value = [Math]::Min($processed, $easyProgressBar.Maximum)
                continue
            }
            if ($realFormat.Code -eq 'PDF') {
                $lastErrorMsg          = 'És un PDF reanomenat'
                $item.SubItems[4].Text = "Error: $lastErrorMsg"
                $item.ForeColor        = [System.Drawing.Color]::DarkRed
                if ($chkErrorLog.Checked) {
                    $errorLogEntries.Add((New-ErrorLogEntry -SourcePath $srcPath -DeclaredExt $ext -RealFormat $realFormat -HasMotW ([bool]$meta.HasMotW) -MotWRemoved $false -DestPath $destPath -Attempts $attemptTrace -FinalError $lastErrorMsg))
                }
                $meta.Done             = $true
                $errCount++
                $processed++
                $progressBar.Value     = [Math]::Min($processed, $progressBar.Maximum)
                $easyProgressBar.Value = [Math]::Min($processed, $easyProgressBar.Maximum)
                continue
            }

            if ((Test-Path -LiteralPath $destPath) -and (-not $chkOverwrite.Checked)) {
                $item.SubItems[4].Text = 'Omès (ja existeix)'
                $item.ForeColor        = [System.Drawing.Color]::DarkGoldenrod
                $meta.Done             = $true
                $skipCount++
                $processed++
                $progressBar.Value     = [Math]::Min($processed, $progressBar.Maximum)
                $easyProgressBar.Value = [Math]::Min($processed, $easyProgressBar.Maximum)
                continue
            }

            $item.SubItems[4].Text = 'Convertint...'
            $item.ForeColor        = [System.Drawing.Color]::DarkBlue
            [System.Windows.Forms.Application]::DoEvents()

            $tempIn  = Join-Path $workDir ('in' + $realFormat.TempExt)
            $tempOut = Join-Path $workDir ('out.' + $targetFormat)

            $cliToolPath = if ($ext -eq '.doc') { $wordConvPath } else { $excelCnvPath }
            $cliToolName = if ($ext -eq '.doc') { 'wordconv' } else { 'excelcnv' }
            $isRealOle2  = ($realFormat.Code -eq 'OLE2')

            $converted       = $false
            $isFallback      = $false
            $usedEngineLabel = ''
            $cliFailedReason = ''
            $comFailedReason = ''

            try {
                Get-ChildItem -LiteralPath $workDir -Force -ErrorAction SilentlyContinue |
                    Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

                [System.IO.File]::Copy($srcPath, $tempIn, $true)
                try {
                    $attrs = [System.IO.File]::GetAttributes($tempIn)
                    if (($attrs -band [System.IO.FileAttributes]::ReadOnly) -ne 0) {
                        [System.IO.File]::SetAttributes($tempIn, ($attrs -band (-bnot [System.IO.FileAttributes]::ReadOnly)))
                    }
                } catch { }

                if ($chkUnblockMotW.Checked) {
                    Remove-MotWFromTempFile -TempPath $tempIn
                    if ($meta.HasMotW) { $motwRemoved = $true }
                }

                # --- Nivell 1: Office CLI (prioritari per a OLE2 reals en mode Automàtic, o exclusiu en OfficeCLI) ---
                $shouldTryCli = ($engineMode -eq 'OfficeCLI') -or ($engineMode -eq 'Auto' -and $isRealOle2 -and $null -ne $cliToolPath)
                if ($shouldTryCli) {
                    if (-not $cliToolPath) {
                        $attemptTrace.Add("CLI ($cliToolName): no trobat al sistema")
                        throw "No s'ha trobat $cliToolName.exe al sistema."
                    }

                    $item.SubItems[4].Text = "Convertint ($cliToolName)..."
                    [System.Windows.Forms.Application]::DoEvents()

                    try {
                        Convert-TempFileWithOfficeCli `
                            -ToolPath       $cliToolPath `
                            -DeclaredExt    $ext `
                            -TempInputPath  $tempIn `
                            -TempOutputPath $tempOut
                        $converted       = $true
                        $usedEngineLabel = "CLI: $cliToolName"
                        $cliCount++
                    } catch {
                        $attemptTrace.Add("CLI ($cliToolName): $(Format-ExceptionDetail $_.Exception)")
                        if ($script:CancelRequested -or $engineMode -eq 'OfficeCLI') {
                            throw
                        }
                        $cliFailedReason = 'Error CLI'
                        $item.SubItems[4].Text = 'Fallback Office COM...'
                        [System.Windows.Forms.Application]::DoEvents()
                    }
                } elseif ($engineMode -eq 'Auto') {
                    $skipReason = if (-not $isRealOle2) { "format '$($realFormat.Code)' no és OLE2" } else { "$cliToolName.exe no trobat" }
                    $attemptTrace.Add("CLI ($cliToolName): omès ($skipReason)")
                }

                # --- Nivell 2: Microsoft Office COM ---
                if (-not $converted -and $engineMode -in @('Auto', 'Office')) {
                    $officeEx = $null

                    if ($ext -eq '.doc') {
                        if (-not $wordComFailed -and $null -eq $wordApp) {
                            try {
                                $wordApp = New-Object -ComObject Word.Application
                                $wordApp.Visible            = $false
                                $wordApp.DisplayAlerts      = 0
                                $wordApp.AutomationSecurity = 3
                            } catch {
                                $wordComFailed = $true
                                $attemptTrace.Add("Word COM (init): $(Format-ExceptionDetail $_.Exception)")
                                if ($engineMode -eq 'Office') {
                                    throw 'Microsoft Word no està instal·lat o accessible via COM.'
                                }
                            }
                        }

                        if ($null -ne $wordApp) {
                            $doc = $null
                            try {
                                $doc = $wordApp.Documents.Open($tempIn, $false, $true, $false, '__nopwd__')
                                if ($null -eq $doc) {
                                    throw 'Word ha bloquejat o no ha pogut obrir el fitxer (Vista protegida / File Block).'
                                }
                                try {
                                    $doc.SaveAs2([ref]$tempOut, [ref]16)
                                } catch {
                                    $doc.SaveAs([ref]$tempOut, [ref]16)
                                }
                                if (-not (Test-IsValidOoxmlFile -Path $tempOut)) {
                                    throw 'Word no ha generat un fitxer .docx vàlid.'
                                }
                                $converted = $true
                            } catch {
                                $officeEx = $_.Exception
                                $attemptTrace.Add("Word COM: $(Format-ExceptionDetail $officeEx)")
                                if (Test-IsComDisconnected $officeEx) {
                                    Release-ComObjectSafe $wordApp
                                    $wordApp = $null
                                }
                            } finally {
                                if ($null -ne $doc) {
                                    try { $doc.Close($false) } catch { }
                                    Release-ComObjectSafe $doc
                                }
                            }
                        }
                    }
                    elseif ($ext -eq '.xls') {
                        if (-not $excelComFailed -and $null -eq $excelApp) {
                            try {
                                $excelApp = New-Object -ComObject Excel.Application
                                $excelApp.Visible            = $false
                                $excelApp.DisplayAlerts      = $false
                                $excelApp.AskToUpdateLinks   = $false
                                $excelApp.AutomationSecurity = 3
                            } catch {
                                $excelComFailed = $true
                                $attemptTrace.Add("Excel COM (init): $(Format-ExceptionDetail $_.Exception)")
                                if ($engineMode -eq 'Office') {
                                    throw 'Microsoft Excel no està instal·lat o accessible via COM.'
                                }
                            }
                        }

                        if ($null -ne $excelApp) {
                            $wb = $null
                            try {
                                $missing = [System.Reflection.Missing]::Value
                                if ($realFormat.Code -eq 'TextCSV') {
                                    $wb = $excelApp.Workbooks.Open(
                                        $tempIn, 0, $true, $missing, '__nopwd__', '__nopwd__',
                                        $true, $missing, $missing, $false, $false, $missing, $false, $true
                                    )
                                } else {
                                    $wb = $excelApp.Workbooks.Open(
                                        $tempIn, 0, $true, $missing, '__nopwd__', '__nopwd__', $true
                                    )
                                }
                                if ($null -eq $wb) {
                                    throw 'Excel ha bloquejat o no ha pogut obrir el fitxer (Vista protegida / File Block).'
                                }
                                $wb.SaveAs($tempOut, 51)
                                if (-not (Test-IsValidOoxmlFile -Path $tempOut)) {
                                    throw 'Excel no ha generat un fitxer .xlsx vàlid.'
                                }
                                $converted = $true
                            } catch {
                                $officeEx = $_.Exception
                                $attemptTrace.Add("Excel COM: $(Format-ExceptionDetail $officeEx)")
                                if (Test-IsComDisconnected $officeEx) {
                                    Release-ComObjectSafe $excelApp
                                    $excelApp = $null
                                }
                            } finally {
                                if ($null -ne $wb) {
                                    try { $wb.Close($false) } catch { }
                                    Release-ComObjectSafe $wb
                                }
                            }
                        }
                    }

                    if ($converted) {
                        $comCount++
                        if ($cliFailedReason) {
                            $isFallback      = $true
                            $usedEngineLabel = 'Fallback COM'
                        } else {
                            $usedEngineLabel = 'Office COM'
                        }
                    } elseif ($null -ne $officeEx) {
                        if (Test-IsPasswordError $officeEx) {
                            throw 'Fitxer protegit amb contrasenya.'
                        }
                        $isBlocked = Test-IsFileBlockOrPolicyError $officeEx
                        if ($engineMode -eq 'Auto' -and $sofficePath) {
                            $comFailedReason = if ($isBlocked) { 'File Block' } else { 'Error Office' }
                            $item.SubItems[4].Text = "Fallback LibreOffice ($comFailedReason)..."
                            [System.Windows.Forms.Application]::DoEvents()
                        } else {
                            if ($isBlocked -and $engineMode -eq 'Auto' -and -not $sofficePath) {
                                $attemptTrace.Add('LibreOffice: no trobat al sistema')
                                throw 'Bloquejat per Office (File Block) i sense LibreOffice.'
                            }
                            throw $officeEx.Message
                        }
                    }
                }

                # --- Nivell 3: LibreOffice Headless (mode directe o fallback final) ---
                if (-not $converted -and $engineMode -in @('Auto', 'LibreOffice')) {
                    if (-not $sofficePath) {
                        $attemptTrace.Add('LibreOffice: no trobat al sistema')
                        throw 'Cap motor disponible (Office CLI, Office COM ni LibreOffice).'
                    }
                    try {
                        Convert-TempFileWithLibreOffice `
                            -SofficePath    $sofficePath `
                            -ProfileDir     $loProfileDir `
                            -TempInputPath  $tempIn `
                            -TempOutputPath $tempOut `
                            -DeclaredExt    $ext `
                            -RealFormatCode $realFormat.Code `
                            -TargetFormat   $targetFormat
                        $converted = $true
                        $loCount++

                        if ($engineMode -eq 'Auto') {
                            $isFallback = $true
                            $fbReason   = if ($comFailedReason) { $comFailedReason } elseif ($cliFailedReason) { $cliFailedReason } else { 'Sense Office' }
                            $usedEngineLabel = "Fallback LO: $fbReason"
                        } else {
                            $usedEngineLabel = 'LibreOffice'
                        }
                    } catch {
                        $attemptTrace.Add("LibreOffice: $(Format-ExceptionDetail $_.Exception)")
                        throw
                    }
                }

                if (-not $converted -or -not (Test-IsValidOoxmlFile -Path $tempOut)) {
                    throw "No s'ha generat cap fitxer de sortida vàlid."
                }

                Copy-FileToDestination -TempSource $tempOut -FinalDest $destPath
                $script:LastEasyDestDir = $destDir

                if ($isFallback) {
                    $item.SubItems[4].Text = "OK ($usedEngineLabel)"
                    $item.ForeColor        = [System.Drawing.Color]::Teal
                } else {
                    $extraFmt = if ($realFormat.IsFake) { " - $($realFormat.Label)" } else { '' }
                    $item.SubItems[4].Text = "OK ($usedEngineLabel$extraFmt)"
                    $item.ForeColor        = [System.Drawing.Color]::DarkGreen
                }
                $okCount++
            } catch {
                $msg = $_.Exception.Message -replace "[\r\n]+", ' '
                if ($msg.Length -gt 85) { $shortMsg = $msg.Substring(0, 82) + '...' } else { $shortMsg = $msg }
                $lastErrorMsg          = $shortMsg
                $item.SubItems[4].Text = "Error: $shortMsg"
                $item.ForeColor        = [System.Drawing.Color]::DarkRed
                if ($chkErrorLog.Checked) {
                    $errorLogEntries.Add((New-ErrorLogEntry -SourcePath $srcPath -DeclaredExt $ext -RealFormat $realFormat -HasMotW ([bool]$meta.HasMotW) -MotWRemoved $motwRemoved -DestPath $destPath -Attempts $attemptTrace -FinalError $msg))
                }
                $errCount++
            }

            $meta.Done = $true
            $processed++
            $progressBar.Value     = [Math]::Min($processed, $progressBar.Maximum)
            $easyProgressBar.Value = [Math]::Min($processed, $easyProgressBar.Maximum)
            [System.Windows.Forms.Application]::DoEvents()
        }

        $logInfoSuffix = ''
        if ($chkErrorLog.Checked -and $errorLogEntries.Count -gt 0) {
            $savedLog = Write-ErrorLogFile `
                -AppDir       $script:AppDir `
                -EngineMode   $engineMode `
                -WordConvPath $wordConvPath `
                -ExcelCnvPath $excelCnvPath `
                -SofficePath  $sofficePath `
                -UnblockMotW  $chkUnblockMotW.Checked `
                -Overwrite    $chkOverwrite.Checked `
                -OutputMode   $(if ($useCommon) { "CommonFolder ($commonDir)" } else { 'SameFolder' }) `
                -OkCount      $okCount `
                -SkipCount    $skipCount `
                -ErrCount     $errCount `
                -Entries      $errorLogEntries

            if ($savedLog) {
                $logInfoSuffix = " | Log: $([System.IO.Path]::GetFileName($savedLog))"
            } else {
                $logInfoSuffix = " | No s'ha pogut crear el log local"
            }
        }

        if ($script:CancelRequested) {
            $stopMsg = "Procés aturat ($okCount OK, $skipCount omesos, $errCount errors).$logInfoSuffix"
            $lblStatus.Text          = $stopMsg
            $lblEasyStatus.Text      = $stopMsg
            $lblEasyStatus.ForeColor = [System.Drawing.Color]::DarkGoldenrod
        } else {
            $lblStatus.Text = "Completat: $okCount OK ($cliCount CLI, $comCount COM, $loCount LO), $skipCount omès/omesos, $errCount error(s).$logInfoSuffix"

            if ($errCount -gt 0) {
                $lblEasyStatus.ForeColor = [System.Drawing.Color]::DarkRed
                if ($errCount -eq 1 -and $okCount -eq 0 -and $skipCount -eq 0 -and $lastErrorMsg) {
                    $lblEasyStatus.Text = "Error: $lastErrorMsg (prem Mode avançat per més detalls)$logInfoSuffix"
                } else {
                    $lblEasyStatus.Text = "Completat amb errors: $okCount OK, $skipCount omesos, $errCount error(s). Prem Mode avançat.$logInfoSuffix"
                }
            } elseif ($skipCount -gt 0 -and $okCount -eq 0) {
                $lblEasyStatus.ForeColor = [System.Drawing.Color]::DarkGoldenrod
                $lblEasyStatus.Text      = "Omès: $skipCount fitxer(s) ja existien (activa sobreescriptura al Mode avançat)."
            } else {
                $lblEasyStatus.ForeColor = [System.Drawing.Color]::DarkGreen
                $lblEasyStatus.Text      = "Completat: $okCount convertit(s), $skipCount omès/omesos, 0 errors."
            }
        }
    } finally {
        if ($null -ne $wordApp) {
            try { $wordApp.Quit($false) } catch { }
            Release-ComObjectSafe $wordApp
            $wordApp = $null
        }
        if ($null -ne $excelApp) {
            try { $excelApp.Quit() } catch { }
            Release-ComObjectSafe $excelApp
            $excelApp = $null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()

        try {
            if (Test-Path -LiteralPath $batchTempRoot) {
                Remove-Item -LiteralPath $batchTempRoot -Recurse -Force -ErrorAction SilentlyContinue
            }
        } catch { }

        Set-UiBusy -Busy $false
    }
}

#endregion

#region Esdeveniments

function Invoke-IncomingPaths {
    param([string[]]$Paths)

    $added = Add-PathsToQueue -Paths $Paths
    if ($script:CurrentMode -eq 'Easy') {
        if ($added -gt 0) {
            if (-not $script:IsConverting) {
                Start-ConversionBatch -OnlyPending
            }
        } elseif (-not $script:IsConverting) {
            $lblEasyStatus.ForeColor = [System.Drawing.Color]::DarkGoldenrod
            $lblEasyStatus.Text      = "No s'ha trobat cap fitxer .doc o .xls vàlid."
        }
    }
}

# Dibuix de la vora discontínua i icona vectorial a la Drop Zone del Mode fàcil
$dropZonePanel.Add_Paint({
    param($sender, $e)
    $g = $e.Graphics
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias

    $borderColor = if ($script:IsDragOverEasy) {
        [System.Drawing.Color]::FromArgb(30, 110, 210)
    } else {
        [System.Drawing.Color]::FromArgb(145, 175, 210)
    }

    $rect = New-Object System.Drawing.Rectangle(4, 4, ($sender.ClientSize.Width - 9), ($sender.ClientSize.Height - 9))
    $pen  = New-Object System.Drawing.Pen($borderColor, 2)
    $pen.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash
    $g.DrawRectangle($pen, $rect)
    $pen.Dispose()

    $cx = [int]($sender.ClientSize.Width / 2)
    $topY = 16
    $iconPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(45, 105, 175), 2.2)
    $g.DrawRectangle($iconPen, $cx - 14, $topY, 28, 34)
    $g.DrawLine($iconPen, $cx, $topY + 8, $cx, $topY + 25)
    $g.DrawLine($iconPen, $cx - 6, $topY + 19, $cx, $topY + 25)
    $g.DrawLine($iconPen, $cx + 6, $topY + 19, $cx, $topY + 25)
    $iconPen.Dispose()
})

$easyDragEnterHandler = {
    param($sender, $e)
    if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        if ($script:CurrentMode -eq 'Easy' -and -not $script:IsDragOverEasy) {
            $script:IsDragOverEasy   = $true
            $dropZonePanel.BackColor = [System.Drawing.Color]::FromArgb(232, 243, 255)
            $dropZonePanel.Invalidate()
        }
    } else {
        $e.Effect = [System.Windows.Forms.DragDropEffects]::None
    }
}

$easyDragLeaveHandler = {
    param($sender, $e)
    if ($script:IsDragOverEasy) {
        $script:IsDragOverEasy   = $false
        $dropZonePanel.BackColor = [System.Drawing.Color]::FromArgb(247, 250, 254)
        $dropZonePanel.Invalidate()
    }
}

$sharedDragDropHandler = {
    param($sender, $e)
    if ($script:IsDragOverEasy) {
        $script:IsDragOverEasy   = $false
        $dropZonePanel.BackColor = [System.Drawing.Color]::FromArgb(247, 250, 254)
        $dropZonePanel.Invalidate()
    }
    if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $dropped = [string[]]$e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        Invoke-IncomingPaths -Paths $dropped
    }
}

foreach ($ctrl in @($form, $easyLayout, $dropZonePanel, $dropInnerLayout, $lblDropTitle, $lblDropSub, $rootLayout, $listView)) {
    $ctrl.Add_DragEnter($easyDragEnterHandler)
    $ctrl.Add_DragDrop($sharedDragDropHandler)
}
$dropZonePanel.Add_DragLeave($easyDragLeaveHandler)
$form.Add_DragLeave($easyDragLeaveHandler)

$easySelectClickHandler = {
    if ($script:IsConverting) { return }
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Title       = 'Selecciona fitxers .doc o .xls per convertir'
    $ofd.Filter      = 'Fitxers Office antics (*.doc;*.xls)|*.doc;*.xls|Documents Word (*.doc)|*.doc|Fulls Excel (*.xls)|*.xls'
    $ofd.Multiselect = $true
    if ($ofd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        Invoke-IncomingPaths -Paths $ofd.FileNames
    }
    $ofd.Dispose()
}
$dropZonePanel.Add_Click($easySelectClickHandler)
$dropInnerLayout.Add_Click($easySelectClickHandler)
$lblDropTitle.Add_Click($easySelectClickHandler)
$lblDropSub.Add_Click($easySelectClickHandler)

$btnToAdvanced.Add_Click({ Set-UiMode -Mode 'Advanced' })
$btnToEasy.Add_Click({ Set-UiMode -Mode 'Easy' })

$btnEasyOpenFolder.Add_Click({
    if ($script:LastEasyDestDir -and (Test-Path -LiteralPath $script:LastEasyDestDir)) {
        Start-Process explorer.exe -ArgumentList "`"$($script:LastEasyDestDir)`""
    }
})

$btnEasyStop.Add_Click({
    $script:CancelRequested  = $true
    $btnEasyStop.Enabled     = $false
    $btnStop.Enabled         = $false
    $lblEasyStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblEasyStatus.Text      = 'Aturant després del fitxer actual...'
    $lblStatus.Text          = 'Aturant després del fitxer actual...'
})

$listView.Add_Resize({ Resize-ListColumns })
$form.Add_Shown({
    Update-OutputControlsState
    Resize-EngineComboBox
    Resize-ListColumns
})

$listView.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Delete) {
        Remove-SelectedItems
    } elseif ($e.Control -and $e.KeyCode -eq [System.Windows.Forms.Keys]::A) {
        foreach ($item in $listView.Items) { $item.Selected = $true }
    }
})

$btnAddFiles.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Title       = 'Selecciona fitxers .doc o .xls'
    $ofd.Filter      = 'Fitxers Office antics (*.doc;*.xls)|*.doc;*.xls|Documents Word (*.doc)|*.doc|Fulls Excel (*.xls)|*.xls'
    $ofd.Multiselect = $true
    if ($ofd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        [void](Add-PathsToQueue -Paths $ofd.FileNames)
    }
    $ofd.Dispose()
})

$btnAddFolder.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = 'Selecciona una carpeta amb fitxers .doc o .xls'
    if ($fbd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        [void](Add-PathsToQueue -Paths @($fbd.SelectedPath))
    }
    $fbd.Dispose()
})

$btnRemoveSel.Add_Click({ Remove-SelectedItems })

$btnClear.Add_Click({
    if ($script:IsConverting) { return }
    $listView.Items.Clear()
    $script:AddedPaths.Clear()
    $progressBar.Value     = 0
    $easyProgressBar.Value = 0
    Update-FileCounter
})

$rbSameFolder.Add_CheckedChanged({ Update-OutputControlsState })
$rbCommonFolder.Add_CheckedChanged({ Update-OutputControlsState })

$btnBrowseCommon.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = 'Selecciona la carpeta en comú de destí'
    if ($txtCommonFolder.Text -and (Test-Path -LiteralPath $txtCommonFolder.Text)) {
        $fbd.SelectedPath = $txtCommonFolder.Text
    }
    if ($fbd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtCommonFolder.Text = $fbd.SelectedPath
    }
    $fbd.Dispose()
})

$btnOpenDest.Add_Click({
    $targetDir = $null
    if ($rbCommonFolder.Checked -and $txtCommonFolder.Text.Trim()) {
        $targetDir = $txtCommonFolder.Text.Trim()
    } elseif ($listView.SelectedItems.Count -gt 0) {
        $targetDir = [System.IO.Path]::GetDirectoryName([string]$listView.SelectedItems[0].Tag.Path)
    } elseif ($listView.Items.Count -gt 0) {
        $targetDir = [System.IO.Path]::GetDirectoryName([string]$listView.Items[0].Tag.Path)
    }

    if ($targetDir -and (Test-Path -LiteralPath $targetDir)) {
        Start-Process explorer.exe -ArgumentList "`"$targetDir`""
    } else {
        [System.Windows.Forms.MessageBox]::Show(
            'No hi ha cap carpeta de destí vàlida per obrir.',
            'Avís',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
    }
})

$btnConvert.Add_Click({ Start-ConversionBatch })
$btnStop.Add_Click({
    $script:CancelRequested  = $true
    $btnStop.Enabled         = $false
    $btnEasyStop.Enabled     = $false
    $lblStatus.Text          = 'Aturant després del fitxer actual...'
    $lblEasyStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblEasyStatus.Text      = 'Aturant després del fitxer actual...'
})

$form.Add_FormClosing({
    $script:CancelRequested = $true
    if ($script:CurrentMode -eq 'Advanced') {
        Save-CurrentConfig
    }
})

#endregion

[void]$form.ShowDialog()
$form.Dispose()