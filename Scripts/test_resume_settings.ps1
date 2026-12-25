$ErrorActionPreference = 'Stop'

$SettingsScript = Join-Path $PSScriptRoot 'resume_settings.ps1'
$CodeRoot = [IO.Path]::GetFullPath((Split-Path -Parent $PSScriptRoot)).TrimEnd('\') + '\'
$TestRoot = Join-Path ([IO.Path]::GetTempPath()) ('resume-settings-test-' + [guid]::NewGuid().ToString('N'))
$DataRoot = Join-Path $TestRoot 'Data'
$ConfigPath = Join-Path $TestRoot 'settings.synthetic.json'
$Utf8NoBom = New-Object Text.UTF8Encoding($false)
$script:AssertionCount = 0

if (([IO.Path]::GetFullPath($TestRoot).TrimEnd('\') + '\').StartsWith($CodeRoot, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Synthetic test directory must be outside the program repository.'
}

function ConvertTo-JsonStringLiteral([string]$Text) {
    $Builder = New-Object Text.StringBuilder
    [void]$Builder.Append('"')
    for ($Index = 0; $Index -lt $Text.Length; $Index++) {
        $Ch = $Text[$Index]
        $Code = [int][char]$Ch
        if ($Ch -eq '"') { [void]$Builder.Append('\"') }
        elseif ($Ch -eq '\') { [void]$Builder.Append('\\') }
        elseif ($Code -lt 32 -or $Code -ge 127) {
            [void]$Builder.AppendFormat('\u{0:x4}', $Code)
        }
        else { [void]$Builder.Append($Ch) }
    }
    [void]$Builder.Append('"')
    return $Builder.ToString()
}

function New-SyntheticConfigJson([hashtable]$Overrides = @{}) {
    $Parts = New-Object Collections.Generic.List[string]
    [void]$Parts.Add('"DataRoot": ' + (ConvertTo-JsonStringLiteral $DataRoot))
    [void]$Parts.Add('"PrivateContact": "public@example.com | personal@example.com | Example City"')
    [void]$Parts.Add('"PublicContact": "public@example.com | Example City"')
    [void]$Parts.Add('"ContactAnchor": "public@example.com"')
    [void]$Parts.Add('"PrivateOnly": ["personal@example.com"]')
    foreach ($Entry in $Overrides.GetEnumerator()) {
        [void]$Parts.Add((ConvertTo-JsonStringLiteral ([string]$Entry.Key)) + ': ' + [string]$Entry.Value)
    }
    return '{' + ($Parts -join ', ') + '}'
}

function Invoke-SettingsLoad([string]$Json) {
    [IO.File]::WriteAllText($ConfigPath, $Json, $Utf8NoBom)
    return & {
        . $SettingsScript -ConfigPath $ConfigPath
        [pscustomobject]@{
            PrivateName = $PrivateName
            PublicName = $PublicName
            CurrentPrivateName = $CurrentPrivateName
            CurrentPublicName = $CurrentPublicName
            CurrentPrivate = $CurrentPrivate
            CurrentPublic = $CurrentPublic
        }
    }
}

function Assert-Equal([string]$Actual, [string]$Expected, [string]$Label) {
    if ($Actual -cne $Expected) {
        throw "FAIL: $Label (expected '$Expected', got '$Actual')"
    }
    $script:AssertionCount++
}

function Assert-Rejected([string]$Json, [string]$Label, [string]$ExpectedPattern = '') {
    $ErrorMessage = $null
    try {
        [void](Invoke-SettingsLoad $Json)
    }
    catch {
        $ErrorMessage = $_.Exception.Message
    }
    if ($null -eq $ErrorMessage) {
        throw "FAIL: Accepted invalid setting for $Label"
    }
    if ($ExpectedPattern -and $ErrorMessage -notmatch $ExpectedPattern) {
        throw "FAIL: Unexpected error for $Label : $ErrorMessage"
    }
    $script:AssertionCount++
}

[void][IO.Directory]::CreateDirectory($DataRoot)
try {
    # 1. Defaults apply when settings are omitted.
    $Defaults = Invoke-SettingsLoad (New-SyntheticConfigJson)
    Assert-Equal $Defaults.PrivateName 'resume-private.docx' 'default ArchivePrivateName'
    Assert-Equal $Defaults.PublicName 'resume-public.docx' 'default ArchivePublicName'
    Assert-Equal $Defaults.CurrentPrivateName 'resume-private.docx' 'default CurrentPrivateName'
    Assert-Equal $Defaults.CurrentPublicName 'resume-public.docx' 'default CurrentPublicName'

    # 2. Valid custom, space, mixed-case, and Unicode names are preserved verbatim.
    $UnicodePrivate = 'R' + [char]0x00E9 + 'sum' + [char]0x00E9 + ' Priv' + [char]0x00E9 + '.docx'
    $UnicodePublic = 'Re' + [char]0x0301 + 'sume' + [char]0x0301 + ' Public.docx'
    $CjkPrivate = 'Cur ' + [char]0x65E5 + [char]0x672C + [char]0x8A9E + ' Priv.docx'
    $CjkPublic = 'Cur ' + [char]0x65E5 + [char]0x672C + [char]0x8A9E + ' Pub.docx'
    $Valid = Invoke-SettingsLoad (New-SyntheticConfigJson @{
        ArchivePrivateName = ConvertTo-JsonStringLiteral $UnicodePrivate
        ArchivePublicName = ConvertTo-JsonStringLiteral $UnicodePublic
        CurrentPrivateName = ConvertTo-JsonStringLiteral $CjkPrivate
        CurrentPublicName = ConvertTo-JsonStringLiteral $CjkPublic
    })
    Assert-Equal $Valid.PrivateName $UnicodePrivate 'Unicode NFC ArchivePrivateName preserved'
    Assert-Equal $Valid.PublicName $UnicodePublic 'Unicode NFD ArchivePublicName preserved'
    Assert-Equal $Valid.CurrentPrivateName $CjkPrivate 'CJK/space CurrentPrivateName preserved'
    Assert-Equal $Valid.CurrentPublicName $CjkPublic 'CJK/space CurrentPublicName preserved'
    Assert-Equal $Valid.CurrentPrivate (Join-Path (Join-Path $DataRoot 'Current') $CjkPrivate) 'CurrentPrivate path'
    Assert-Equal $Valid.CurrentPublic (Join-Path (Join-Path $DataRoot 'Current') $CjkPublic) 'CurrentPublic path'

    $CrossPair = Invoke-SettingsLoad (New-SyntheticConfigJson @{
        ArchivePrivateName = ConvertTo-JsonStringLiteral 'Custom-Private.v1.docx'
        ArchivePublicName = ConvertTo-JsonStringLiteral 'Custom-Public.v1.DOCX'
        CurrentPrivateName = ConvertTo-JsonStringLiteral 'Custom-Private.v1.docx'
        CurrentPublicName = ConvertTo-JsonStringLiteral 'Custom-Public.v1.DOCX'
    })
    Assert-Equal $CrossPair.PrivateName 'Custom-Private.v1.docx' 'cross-pair ArchivePrivateName'
    Assert-Equal $CrossPair.PublicName 'Custom-Public.v1.DOCX' 'cross-pair ArchivePublicName'

    $NonReserved = Invoke-SettingsLoad (New-SyntheticConfigJson @{
        ArchivePrivateName = ConvertTo-JsonStringLiteral 'my-CON.docx'
        ArchivePublicName = ConvertTo-JsonStringLiteral 'resume.CON.docx'
        CurrentPrivateName = ConvertTo-JsonStringLiteral 'COM10.docx'
        CurrentPublicName = ConvertTo-JsonStringLiteral 'CONSOLE.docx'
    })
    Assert-Equal $NonReserved.PrivateName 'my-CON.docx' 'non-reserved substring'
    Assert-Equal $NonReserved.PublicName 'resume.CON.docx' 'non-reserved second label'
    Assert-Equal $NonReserved.CurrentPrivateName 'COM10.docx' 'non-reserved COM10'
    Assert-Equal $NonReserved.CurrentPublicName 'CONSOLE.docx' 'non-reserved CONSOLE'

    # 3. Explicit invalid JSON types and empty values must fail instead of falling back.
    $AllKeys = @('ArchivePrivateName', 'ArchivePublicName', 'CurrentPrivateName', 'CurrentPublicName')
    $InvalidRawValues = @(
        'null',
        '123',
        '1.5',
        'true',
        'false',
        '[]',
        '["resume-private.docx"]',
        '{}',
        '""',
        '"   "'
    )
    foreach ($Key in $AllKeys) {
        $Pattern = [regex]::Escape($Key)
        foreach ($RawValue in $InvalidRawValues) {
            Assert-Rejected (New-SyntheticConfigJson @{ $Key = $RawValue }) "$Key = $RawValue" $Pattern
        }
    }

    # 4. Unsafe plain-basename strings rejected for all four settings.
    $DrivePrefix = 'C' + ':'
    $InvalidNames = @(
        ' resume.docx',
        'resume.docx ',
        ("`tresume.docx"),
        ("resume.docx`t"),
        ('resume' + [char]0x0000 + '.docx'),
        ("resume`n.docx"),
        ("resume`r.docx"),
        ('resume' + [char]0x001F + '.docx'),
        ('resume' + [char]0x007F + '.docx'),
        ('resume' + [char]0x202E + '.docx'),
        ('resume' + [char]0x200B + '.docx'),
        ('resume' + [char]0xFEFF + '.docx'),
        ('resume' + [char]0x00AD + '.docx'),
        ('resume' + [char]0xDB40 + [char]0xDC01 + '.docx'),
        ('resume' + [char]0xFFFD + '.docx'),
        '../escape.docx',
        '..\escape.docx',
        'sub/private.docx',
        'sub\private.docx',
        '/tmp/private.docx',
        ($DrivePrefix + '\temp\private.docx'),
        ($DrivePrefix + 'private.docx'),
        '\\server\share\private.docx',
        'private.docx:stream',
        'bad<name>.docx',
        'bad>name.docx',
        'bad*name.docx',
        'bad?name.docx',
        'bad"name.docx',
        'bad|name.docx',
        'private.pdf',
        'private.docm',
        'private',
        'private.docx.',
        '.docx',
        '..docx',
        '.hidden.docx',
        'resume..docx',
        'resume .docx',
        'resume. .docx',
        'CON.docx',
        'prn.docx',
        'AUX.docx',
        'nul.docx',
        'COM0.docx',
        'COM1.docx',
        'com9.docx',
        'LPT0.docx',
        'LPT1.docx',
        ('COM' + [char]0x00B9 + '.docx'),
        ('LPT' + [char]0x00B2 + '.docx'),
        ('COM' + [char]0x00B3 + '.docx'),
        'CONIN$.docx',
        'CONOUT$.docx',
        'CLOCK$.docx',
        'CON.extra.docx',
        'nul .extra.docx'
    )
    foreach ($Key in $AllKeys) {
        $Pattern = [regex]::Escape($Key)
        foreach ($Bad in $InvalidNames) {
            Assert-Rejected (New-SyntheticConfigJson @{ $Key = (ConvertTo-JsonStringLiteral $Bad) }) "$Key = $Bad" $Pattern
        }
        # Replacement char literal and malformed UTF-16 surrogates in JSON
        $UnicodePattern = $Pattern + '.*valid Unicode'
        Assert-Rejected (New-SyntheticConfigJson @{ $Key = ('"resume' + [char]0xFFFD + '.docx"') }) "$Key = literal replacement char" $UnicodePattern
        Assert-Rejected (New-SyntheticConfigJson @{ $Key = '"\ud800.docx"' }) "$Key = unpaired high surrogate" $UnicodePattern
        Assert-Rejected (New-SyntheticConfigJson @{ $Key = '"\udc00.docx"' }) "$Key = unpaired low surrogate" $UnicodePattern
        Assert-Rejected (New-SyntheticConfigJson @{ $Key = '"\udc00\ud800.docx"' }) "$Key = reversed surrogate pair" $UnicodePattern
    }

    # Direct function checks reject unpaired UTF-16 surrogates and U+FFFD without JSON conversion,
    # while preserving valid supplementary-plane Unicode surrogate pairs.
    [IO.File]::WriteAllText($ConfigPath, (New-SyntheticConfigJson), $Utf8NoBom)
    & {
        . $SettingsScript -ConfigPath $ConfigPath
        $DirectInvalidUnicode = @(
            ('resume' + [char]0xFFFD + '.docx'),
            ([string][char]0xD800 + '.docx'),
            ([string][char]0xDC00 + '.docx'),
            ('resume' + [char]0xD800 + 'a.docx'),
            ('resume' + [char]0xDC00 + [char]0xD800 + '.docx'),
            ('resume' + [char]0xD800 + [char]0xD83D + [char]0xDE00 + '.docx'),
            ('resume' + [char]0xD83D + [char]0xDE00 + [char]0xDC00 + '.docx')
        )
        foreach ($Key in $AllKeys) {
            $UnicodePattern = [regex]::Escape($Key) + '.*valid Unicode'
            foreach ($Bad in $DirectInvalidUnicode) {
                $ErrorMessage = $null
                try {
                    [void](Assert-ResumeFilename $Bad $Key)
                }
                catch {
                    $ErrorMessage = $_.Exception.Message
                }
                if ($null -eq $ErrorMessage) {
                    throw "FAIL: Assert-ResumeFilename accepted invalid Unicode for $Key"
                }
                if ($ErrorMessage -notmatch $UnicodePattern) {
                    throw "FAIL: Unexpected error for direct $Key : $ErrorMessage"
                }
                $script:AssertionCount++
            }
        }
        $ValidPair = 'Resume ' + [char]0xD842 + [char]0xDFB7 + '.docx'
        Assert-Equal (Assert-ResumeFilename $ValidPair 'ArchivePrivateName') $ValidPair 'direct valid surrogate pair preserved'
    }
    $ValidPairJson = 'Resume ' + [char]0xD842 + [char]0xDFB7 + '.docx'
    $PairLoaded = Invoke-SettingsLoad (New-SyntheticConfigJson @{ ArchivePrivateName = ConvertTo-JsonStringLiteral $ValidPairJson })
    Assert-Equal $PairLoaded.PrivateName $ValidPairJson 'JSON valid surrogate pair preserved'

    # 5. Normalization-equivalent, case-insensitive, sharp-s, and final-sigma pair collisions rejected.
    $DuplicatePairs = @(
        @('same.docx', 'same.docx'),
        @('Resume-A.docx', 'resume-a.DOCX'),
        @(('re' + [char]0x0301 + 'sume.docx'), ('r' + [char]0x00E9 + 'sume.docx')),
        @(('Re' + [char]0x0301 + 'sume.docx'), ('R' + [char]0x00C9 + 'SUME.docx')),
        @(('Stra' + [char]0x00DF + 'e.docx'), 'STRASSE.docx'),
        @(('Stra' + [char]0x1E9E + 'e.docx'), ('stra' + [char]0x00DF + 'e.docx')),
        @(([string][char]0x03C2 + '.docx'), ([string][char]0x03C3 + '.docx'))
    )
    foreach ($Pair in $DuplicatePairs) {
        Assert-Rejected (New-SyntheticConfigJson @{
            ArchivePrivateName = ConvertTo-JsonStringLiteral $Pair[0]
            ArchivePublicName = ConvertTo-JsonStringLiteral $Pair[1]
        }) "duplicate Archive pair $($Pair[0]) / $($Pair[1])" 'must differ'
        Assert-Rejected (New-SyntheticConfigJson @{
            CurrentPrivateName = ConvertTo-JsonStringLiteral $Pair[0]
            CurrentPublicName = ConvertTo-JsonStringLiteral $Pair[1]
        }) "duplicate Current pair $($Pair[0]) / $($Pair[1])" 'must differ'
    }

    # 6. Explicit name colliding with omitted default rejected.
    Assert-Rejected (New-SyntheticConfigJson @{ ArchivePrivateName = ConvertTo-JsonStringLiteral 'resume-public.docx' }) 'ArchivePrivateName collides with default' 'must differ'
    Assert-Rejected (New-SyntheticConfigJson @{ ArchivePublicName = ConvertTo-JsonStringLiteral 'RESUME-PRIVATE.DOCX' }) 'ArchivePublicName collides with default' 'must differ'
    Assert-Rejected (New-SyntheticConfigJson @{ CurrentPrivateName = ConvertTo-JsonStringLiteral 'resume-public.docx' }) 'CurrentPrivateName collides with default' 'must differ'
    Assert-Rejected (New-SyntheticConfigJson @{ CurrentPublicName = ConvertTo-JsonStringLiteral 'RESUME-PRIVATE.DOCX' }) 'CurrentPublicName collides with default' 'must differ'

    # 7. Ensure no documents or folders were created inside DataRoot.
    $DataEntries = @(Get-ChildItem -LiteralPath $DataRoot -Force)
    if ($DataEntries.Count -ne 0) {
        throw "FAIL: Expected empty DataRoot, found $($DataEntries.Count) entries."
    }
    $script:AssertionCount++

    Write-Output "PASS: resume_settings.ps1 synthetic filename guard checks passed ($($script:AssertionCount) assertions)."
}
finally {
    if (Test-Path -LiteralPath $TestRoot) {
        $resolvedTestRoot = (Resolve-Path -LiteralPath $TestRoot).Path
        $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\') + '\'
        if (-not $resolvedTestRoot.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase) -or [IO.Path]::GetFileName($resolvedTestRoot) -notmatch '^resume-settings-test-[0-9a-f]{32}$') { throw 'Refusing cleanup outside the synthetic temporary test root.' }
        Remove-Item -LiteralPath $resolvedTestRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
