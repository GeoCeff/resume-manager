param([string]$ConfigPath = $env:RESUME_MANAGER_CONFIG)

$ErrorActionPreference = 'Stop'

function Open-ResumeWordDocument($Application,[string]$Path,[bool]$ReadOnly = $false) {
    $PreviousSecurity = $Application.AutomationSecurity
    $PreviousLinks = $Application.Options.UpdateLinksAtOpen
    try {
        $Application.AutomationSecurity = 3
        $Application.Options.UpdateLinksAtOpen = $false
        return $Application.Documents.Open($Path,$false,$ReadOnly,$false)
    }
    finally {
        $Application.AutomationSecurity = $PreviousSecurity
        $Application.Options.UpdateLinksAtOpen = $PreviousLinks
    }
}
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $env:LOCALAPPDATA 'ResumeManager\settings.local.json'
}
if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
    throw "Local settings not found: $ConfigPath. Follow README.md to create settings outside the program repository."
}
$ConfigPath = (Resolve-Path -LiteralPath $ConfigPath).Path
$Settings = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
$CodeRoot = [IO.Path]::GetFullPath((Split-Path -Parent $PSScriptRoot)).TrimEnd('\') + '\'
if ($ConfigPath.StartsWith($CodeRoot, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Personal settings must be stored outside the program repository.'
}
foreach ($Key in @('DataRoot','PrivateContact','PublicContact','ContactAnchor')) {
    if ([string]::IsNullOrWhiteSpace($Settings.$Key)) { throw "Missing local setting: $Key" }
}
if (-not $Settings.PrivateOnly -or $Settings.PrivateOnly -isnot [array]) { throw 'PrivateOnly must be a nonempty array of private contact values.' }
$Root = [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($Settings.DataRoot))
if (($Root.TrimEnd('\') + '\').StartsWith($CodeRoot, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Resume data must be stored outside the program repository.'
}
$CurrentDir = Join-Path $Root 'Current'
$UpdatesDir = Join-Path $Root 'Updates'
$WindowsReservedResumeName = '\A(?:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|CLOCK\$|(?:COM|LPT)[0-9' + [char]0x00B9 + [char]0x00B2 + [char]0x00B3 + '])\z'

function Assert-ResumeFilename($Value, [string]$Setting) {
    if ($Value -isnot [string]) {
        throw "$Setting must be a plain .docx filename string."
    }
    if ($Value.Length -eq 0 -or $Value -cne $Value.Trim()) {
        throw "$Setting must be a nonempty .docx filename without leading or trailing whitespace."
    }
    for ($Index = 0; $Index -lt $Value.Length; $Index++) {
        $Code = [int][char]$Value[$Index]
        if ($Code -eq 0xFFFD -or ([char]::IsSurrogate($Value, $Index) -and -not [char]::IsSurrogatePair($Value, $Index))) {
            throw "$Setting must contain valid Unicode characters."
        }
        $Category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($Value, $Index)
        if ($Code -lt 32 -or $Code -eq 127 -or $Category -eq [Globalization.UnicodeCategory]::Format) {
            throw "$Setting must not contain control or invisible formatting characters."
        }
        if ([char]::IsSurrogatePair($Value, $Index)) {
            $Index++
        }
    }
    if ($Value.IndexOfAny([char[]]'<>:"/\|?*') -ge 0) {
        throw "$Setting must be a plain filename without path separators or reserved characters."
    }
    if ([IO.Path]::GetFileName($Value) -cne $Value -or [IO.Path]::IsPathRooted($Value) -or -not [string]::IsNullOrEmpty([IO.Path]::GetPathRoot($Value))) {
        throw "$Setting must be a plain basename without directory components."
    }
    if ($Value.StartsWith('.', [StringComparison]::Ordinal)) {
        throw "$Setting must not start with a dot."
    }
    $Extension = [IO.Path]::GetExtension($Value)
    if (-not $Extension.Equals('.docx', [StringComparison]::OrdinalIgnoreCase)) {
        throw "$Setting must end with .docx."
    }
    $Stem = [IO.Path]::GetFileNameWithoutExtension($Value)
    if ([string]::IsNullOrEmpty($Stem) -or $Stem.EndsWith(' ', [StringComparison]::Ordinal) -or $Stem.EndsWith('.', [StringComparison]::Ordinal)) {
        throw "$Setting must have a valid basename before .docx without trailing dots or spaces."
    }
    $FirstLabel = $Stem.Split([char[]]@('.'), 2)[0].TrimEnd([char]' ')
    if ([regex]::IsMatch($FirstLabel, $WindowsReservedResumeName, ([Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::CultureInvariant))) {
        throw "$Setting must not use a Windows reserved device name."
    }
    try {
        [void]$Value.Normalize([Text.NormalizationForm]::FormC)
    }
    catch [ArgumentException] {
        throw "$Setting must contain valid Unicode characters."
    }
    return $Value
}

function Get-ResumeFilenameKey([string]$Name) {
    $Normalized = $Name.Normalize([Text.NormalizationForm]::FormC)
    return $Normalized.Replace([string][char]0x00DF, 'ss').Replace([string][char]0x1E9E, 'ss').Replace([string][char]0x03C2, [string][char]0x03C3)
}

function Get-ResumeFilenameSetting($Settings, [string]$Setting, [string]$DefaultValue) {
    $Property = $Settings.PSObject.Properties[$Setting]
    if ($null -eq $Property) {
        return $DefaultValue
    }
    return Assert-ResumeFilename $Property.Value $Setting
}

$PrivateName = Get-ResumeFilenameSetting $Settings 'ArchivePrivateName' 'resume-private.docx'
$PublicName = Get-ResumeFilenameSetting $Settings 'ArchivePublicName' 'resume-public.docx'
$CurrentPrivateName = Get-ResumeFilenameSetting $Settings 'CurrentPrivateName' 'resume-private.docx'
$CurrentPublicName = Get-ResumeFilenameSetting $Settings 'CurrentPublicName' 'resume-public.docx'
if ([string]::Equals((Get-ResumeFilenameKey $PrivateName), (Get-ResumeFilenameKey $PublicName), [StringComparison]::OrdinalIgnoreCase) -or
    [string]::Equals((Get-ResumeFilenameKey $CurrentPrivateName), (Get-ResumeFilenameKey $CurrentPublicName), [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Private and public filenames must differ.'
}
$CurrentPrivate = Join-Path $CurrentDir $CurrentPrivateName
$CurrentPublic = Join-Path $CurrentDir $CurrentPublicName
$WebsitePublic = [Environment]::ExpandEnvironmentVariables([string]$Settings.WebsitePublicPath)
if ($WebsitePublic -and ([IO.Path]::GetFullPath($WebsitePublic)).StartsWith($CodeRoot, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Website document destination must be outside the program repository.'
}
$PythonExe = if ($Settings.PythonExe) { [Environment]::ExpandEnvironmentVariables([string]$Settings.PythonExe) } else { 'python.exe' }
$VariantScript = Join-Path $PSScriptRoot 'update_resume_projects.py'
