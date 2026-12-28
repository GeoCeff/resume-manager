param([string]$PythonExe='python.exe',[string]$OutputDirectory='',[switch]$ComparisonOnly)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'manager_dialogs.ps1')
function Test-ComparisonNavigation {
function Assert-Test([bool]$Condition,[string]$Message){if(-not $Condition){throw "FAIL: $Message"};Write-Output "PASS: $Message"}
function All-Controls($Parent){foreach($Child in $Parent.Controls){$Child;All-Controls $Child}}
$Text="--- older`n+++ newer`n@@ -1,3 +1,3 @@`n-Old example`n+New example`n Context`n-Second old`n+Second new"
$Normalized=$Text.Replace("`n","`r`n")
$Changes=@(Get-ComparisonChanges $Text)
Assert-Test ((Test-ComparisonText $Text) -and $Changes.Count -eq 2) 'unified diff detects two hunks'
Assert-Test ($Normalized.Substring($Changes[0].Start,$Changes[0].Length) -eq "-Old example`r`n+New example") 'first selection excludes headers and context'
Assert-Test ($Normalized.Substring($Changes[1].Start,$Changes[1].Length) -eq "-Second old`r`n+Second new") 'last change selected exactly'
Assert-Test ((Test-ComparisonText 'No body text changes.') -and @(Get-ComparisonChanges 'No body text changes.').Count -eq 0) 'unchanged body has no segments'
function Test-Dialog([string]$Title,[string]$Body,[scriptblock]$Check){
    $Result=@{Done=$false;Error=''}; $Timer=New-Object Windows.Forms.Timer; $Timer.Interval=150
    $Timer.Add_Tick({
        $Win=@([Windows.Forms.Application]::OpenForms|Where-Object {$_.Text -eq $Title})|Select-Object -Last 1
        if(-not $Win -or $Result.Done){return}
        $Result.Done=$true
        try{& $Check $Win @(All-Controls $Win)}catch{$Result.Error=$_.Exception.Message}finally{$Win.Close()}
    })
    $Timer.Start()
    try{Show-ReadOnlyText $null $Title $Body 'Synthetic example, no personal documents.'}
    finally{$Timer.Stop();$Timer.Dispose()}
    if(-not $Result.Done){throw "Dialog not inspected: $Title"}
    if($Result.Error){throw $Result.Error}
}
Test-Dialog 'Resume Manager - Text Comparison (Public)' $Text {
    param($Win,$All)
    $Box=@($All|Where-Object {$_ -is [Windows.Forms.TextBox]})[0]
    $Next=@($All|Where-Object {$_.AccessibleName -eq 'Next change'})[0]
    $Previous=@($All|Where-Object {$_.AccessibleName -eq 'Previous change'})[0]
    $Pos=@($All|Where-Object {$_.AccessibleName -eq 'Change position'})[0]
    $Wrap=@($All|Where-Object {$_.AccessibleName -eq 'Wrap long lines'})[0]
    Assert-Test ($Box.ReadOnly -and $Next.Enabled -and $Previous.Enabled) 'read-only diff provides two navigation controls'
    $Next.PerformClick(); Assert-Test ($Box.SelectedText -match 'Old example' -and $Pos.Text -eq 'Change 1 of 2') 'next selects first change'
    $Next.PerformClick(); Assert-Test ($Box.SelectedText -match 'Second old' -and $Pos.Text -eq 'Change 2 of 2') 'next selects second change'
    $Wrap.Checked=$false; Assert-Test ($Box.SelectedText -match 'Second old') 'wrap change preserves selected hunk'
    $Next.PerformClick(); Assert-Test ($Pos.Text -match 'Change 1 of 2.*wrapped') 'next wraps'
    $Previous.PerformClick(); Assert-Test ($Pos.Text -match 'Change 2 of 2.*wrapped') 'previous wraps'
    Assert-Test ($Box.Text -eq $Normalized) 'navigation leaves exact comparison text unchanged'
}
Test-Dialog 'Resume Manager - Text Comparison (Private)' 'No body text changes.' {
    param($Win,$All)
    $Next=@($All|Where-Object {$_.AccessibleName -eq 'Next change'})[0]
    Assert-Test ($null -ne $Next -and -not $Next.Enabled) 'unchanged comparison disables navigation'
}
Test-Dialog 'Resume Manager - Synthetic general text' $Text {
    param($Win,$All)
    Assert-Test (@($All|Where-Object {$_.AccessibleName -eq 'Next change'}).Count -eq 0) 'other read-only dialogs do not gain comparison controls'
}
Write-Output 'All synthetic comparison navigation tests passed.'
}
Test-ComparisonNavigation
if($ComparisonOnly){return}
$PythonExe=Test-Prerequisites $PythonExe
if(-not $OutputDirectory){$OutputDirectory=$env:TEMP}
$TestRoot=Join-Path $OutputDirectory ('resume-features-'+[guid]::NewGuid().ToString('N')+' '+[char]0xE9)
[void][IO.Directory]::CreateDirectory($TestRoot)
$SettingsDir=Join-Path $TestRoot 'Settings'; [void][IO.Directory]::CreateDirectory($SettingsDir)
$Config=Join-Path $SettingsDir 'settings.local.json'
$Source=Join-Path $TestRoot 'example.docx'
[void](Invoke-ResumePython $PythonExe @((Join-Path $PSScriptRoot 'update_resume_projects.py'),'--create-example',$Source))
$FakePhone='555'+'-0100'
$Fixture=[pscustomobject]@{DataRoot=(Join-Path $TestRoot 'General');PrivateContact=('public@example.com | personal@example.com | '+$FakePhone+' | Example City');PublicContact='public@example.com | Example City';ContactAnchor='public@example.com';PrivateOnly=@('personal@example.com',$FakePhone);PythonExe=$PythonExe;WebsitePublicPath=(Join-Path $TestRoot 'Website\public.docx');Extra=('UTF8 '+[char]0xE9)}
[void][IO.Directory]::CreateDirectory((Join-Path $TestRoot 'Website'))
Save-LocalSettings $Config $Fixture
function Assert-Test([bool]$Condition,[string]$Name){if(-not $Condition){throw ('FAIL: '+$Name)}; Write-Output ('PASS: '+$Name)}
function Assert-Fails([scriptblock]$Action,[string]$Name){$Failed=$false;try{& $Action | Out-Null}catch{$Failed=$true};Assert-Test $Failed $Name}
function Count-Versions {return @(Get-ArchiveDirectories $UpdatesDir).Count}
function Pump-Until([scriptblock]$Condition,[int]$Seconds=60){
    $Deadline=[datetime]::UtcNow.AddSeconds($Seconds)
    do{[Windows.Forms.Application]::DoEvents();if(& $Condition){return};Start-Sleep -Milliseconds 100}while([datetime]::UtcNow -lt $Deadline)
    throw ('Timed out: '+$StatusValue.Text+' '+$ErrorDetail.Text)
}
function Pump-Seconds([int]$Seconds){$Deadline=[datetime]::UtcNow.AddSeconds($Seconds);while([datetime]::UtcNow -lt $Deadline){[Windows.Forms.Application]::DoEvents();Start-Sleep -Milliseconds 100}}
function Add-TestText([string]$Marker){$Range=$script:WordDocument.Content;$Range.Collapse(0);$Range.InsertBefore($Marker+"`r");[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Range)}
function Tree-Hashes([string]$Folder){return (@(Get-ChildItem -LiteralPath $Folder -File -Recurse | Sort-Object FullName | ForEach-Object { $_.FullName+'|'+(Get-FileHash -LiteralPath $_.FullName).Hash}) -join "`n")}
function Controls($Parent){foreach($Child in $Parent.Controls){$Child;Controls $Child}}
function Inspect-Dialog([scriptblock]$Open,[scriptblock]$Check){
    $Result=@{Done=$false;Error=''};$Probe=New-Object Windows.Forms.Timer;$Probe.Interval=200
    $Probe.Add_Tick({$Window=@([Windows.Forms.Application]::OpenForms | Where-Object {$_.Text -like 'Resume Manager -*'})|Select-Object -Last 1;if(-not $Window -or $Result.Done){return};$Result.Done=$true;try{& $Check $Window @(Controls $Window)}catch{$Result.Error=$_.Exception.Message}finally{$Window.Close()}})
    $Probe.Start();try{& $Open}finally{$Probe.Stop();$Probe.Dispose()};if($Result.Error){throw $Result.Error};Assert-Test $Result.Done 'native dialog opened and cancelled'
}
function New-MadeUpName([int]$Month,[string]$Suffix=''){return ('{0}-0{1}-0{1}_0{1}-00-00' -f 2031,$Month)+$Suffix}
function Test-HistoryFilter {
    $Rows=@(
        [pscustomobject]@{Order=0;Name=(New-MadeUpName 3);Path='third';Date='Mar 3, 2031';Label='Added internship';Complete=$true}
        [pscustomobject]@{Order=1;Name=(New-MadeUpName 2 '-2');Path='second';Date='Feb 2, 2031';Label='';Complete=$false}
        [pscustomobject]@{Order=2;Name=(New-MadeUpName 1);Path='first';Date='Jan 1, 2031';Label='Draft [old]';Complete=$true})
    $Paths={param($Found) @($Found | ForEach-Object {$_.Path}) -join ','}
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows)) -eq 'third,second,first') 'history defaults to every version, newest first'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows -OldestFirst)) -eq 'first,second,third') 'history sorts oldest first'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows 'MAR 2031')) -eq 'third') 'history search matches every word of a recorded date, ignoring case'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows (New-MadeUpName 2))) -eq 'second') 'history search matches a folder name'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows ' internship ')) -eq 'third') 'history search matches a label and ignores outer spaces'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows '[old]')) -eq 'first') 'history search treats special characters literally'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows '' 'Complete')) -eq 'third,first') 'history filters complete versions'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows '' 'Incomplete')) -eq 'second') 'history filters incomplete versions'
    Assert-Test ((& $Paths (Select-HistoryRecords $Rows 'internship' 'Incomplete')) -eq '') 'history search and status combine'
    Assert-Test (@(Select-HistoryRecords @() 'anything').Count -eq 0) 'history filter accepts an empty history'
}
function Test-HistoryView {
    # Function-local settings and stubs: made-up folders, empty placeholder files, nothing opened or compared.
    $Root=Join-Path $TestRoot 'Made-up History'; $UpdatesDir=Join-Path $Root 'Updates'; $PrivateName='made-up-private.docx'; $PublicName='made-up-public.docx'
    $Captured=@{Opened=0;Arguments=@()}
    function Open-LocalFile([string]$Path){$Captured.Opened++}
    function Invoke-ResumePython([string]$Python,[string[]]$Arguments){$Captured.Arguments=$Arguments;return '"Made-up comparison"'}
    function Show-ReadOnlyText($Owner,[string]$Title,[string]$Text,[string]$Guidance){$Captured.Title=$Title;$Captured.Text=$Text;$Captured.Guidance=$Guidance}
    $Third=New-MadeUpName 3; $Second=New-MadeUpName 2 '-2'; $First=New-MadeUpName 1
    $Fourth=New-MadeUpName 4
    foreach($Folder in @($Fourth,$Third,$Second,$First)){
        [void][IO.Directory]::CreateDirectory((Join-Path $UpdatesDir $Folder))
        foreach($File in @('made-up-private.docx','made-up-public.docx','made-up-private.pdf','made-up-public.pdf')){
            if($Folder -eq $Fourth -and $File -eq 'made-up-public.docx'){continue}
            if($Folder -ne $Second -or $File -like '*.docx'){[IO.File]::WriteAllText((Join-Path (Join-Path $UpdatesDir $Folder) $File),'')}
        }
    }
    Set-VersionNote $Root $Third 'Added internship'
    $Before=Tree-Hashes $UpdatesDir
    Inspect-Dialog {Show-HistoryDialog $Form} {
        param($Window,$All)
        $Find={param([string]$Wanted) @($All | Where-Object {$_.AccessibleName -eq $Wanted})[0]}
        $ViewList=& $Find 'Archived resume versions'; $ViewSearch=& $Find 'Search date, folder, or label'; $ViewStatus=& $Find 'Status filter'; $ViewSort=& $Find 'Sort order'; $ViewReset=& $Find 'Reset Filters'
        $ViewCount=@($All | Where-Object {$_.Text -like 'Showing *'})[0]; $ViewEmpty=@($All | Where-Object {$_.Text -like 'No versions match*'})[0]
        $ViewHint=& $Find 'Selection status'
        $OpenPub=& $Find 'Open Public PDF'; $OpenPriv=& $Find 'Open Private PDF'; $OpenDir=& $Find 'Open Folder'
        $RestoreBtn=& $Find 'Restore as New Version'; $LabelBtn=& $Find 'Label Version'; $VariantBox=& $Find 'Variant to compare'; $CompareBtn=& $Find 'Compare Two Versions'
        $Listed={@($ViewList.Items | ForEach-Object {Split-Path -Leaf ([string]$_.Tag)}) -join ','}
        $Picked={@($ViewList.SelectedItems | ForEach-Object {Split-Path -Leaf ([string]$_.Tag)}) -join ','}
        Assert-Test ((& $Listed) -eq "$Fourth,$Third,$Second,$First" -and $ViewCount.Text -eq 'Showing 4 of 4 versions' -and -not (& $Picked)) 'history opens unfiltered with nothing selected'
        Assert-Test (-not $OpenPub.Enabled -and -not $OpenPriv.Enabled -and -not $OpenDir.Enabled -and -not $RestoreBtn.Enabled -and -not $LabelBtn.Enabled -and -not $VariantBox.Enabled -and -not $CompareBtn.Enabled -and $ViewHint.Text -like 'None selected*') 'no selection disables all history actions and shows hint'
        $ViewList.Items[0].Selected=$true
        Assert-Test ($OpenPub.Enabled -and $OpenPriv.Enabled -and $OpenDir.Enabled -and $LabelBtn.Enabled -and -not $RestoreBtn.Enabled -and -not $VariantBox.Enabled -and -not $CompareBtn.Enabled -and $ViewHint.Text -like '*public DOCX missing*') 'one row missing public DOCX disables restore while allowing other actions'
        $ViewList.SelectedItems.Clear(); $ViewList.Items[1].Selected=$true
        Assert-Test ($OpenPub.Enabled -and $OpenPriv.Enabled -and $OpenDir.Enabled -and $LabelBtn.Enabled -and $RestoreBtn.Enabled -and -not $VariantBox.Enabled -and -not $CompareBtn.Enabled -and $ViewHint.Text -like '1 selected*') 'one eligible row enables single-version actions and restore'
        $ViewList.Items[2].Selected=$true
        Assert-Test (-not $OpenPub.Enabled -and -not $OpenPriv.Enabled -and -not $OpenDir.Enabled -and -not $LabelBtn.Enabled -and -not $RestoreBtn.Enabled -and $VariantBox.Enabled -and $CompareBtn.Enabled -and $ViewHint.Text -like '2 selected*') 'two selected rows enable comparison and variant selector only'
        $ViewList.Items[3].Selected=$true
        Assert-Test (-not $OpenPub.Enabled -and -not $OpenPriv.Enabled -and -not $OpenDir.Enabled -and -not $LabelBtn.Enabled -and -not $RestoreBtn.Enabled -and -not $VariantBox.Enabled -and -not $CompareBtn.Enabled -and $ViewHint.Text -like '3 selected*') 'three or more selected rows disable all history actions'
        $ViewList.SelectedItems.Clear(); $ViewList.Items[1].Selected=$true; $ViewList.Items[2].Selected=$true
        $ViewSearch.Text='internship'
        Assert-Test ((& $Listed) -eq $Third -and (& $Picked) -eq $Third -and $ViewCount.Text -eq 'Showing 1 of 4 versions' -and $RestoreBtn.Enabled -and -not $CompareBtn.Enabled) 'search keeps the visible selection and updates count and actions'
        $ViewReset.PerformClick()
        Assert-Test ($ViewList.Items.Count -eq 4 -and (& $Picked) -eq $Third -and -not $ViewSearch.Text) 'reset shows every version without restoring a hidden selection'
        $ViewSort.SelectedIndex=1
        Assert-Test ((& $Listed) -eq "$First,$Second,$Third,$Fourth" -and (& $Picked) -eq $Third) 'sorting preserves the selection'
        $ViewStatus.SelectedItem='Incomplete'
        Assert-Test ((& $Listed) -eq "$Second,$Fourth" -and -not (& $Picked) -and -not $OpenPub.Enabled -and -not $RestoreBtn.Enabled -and -not $CompareBtn.Enabled) 'status filter clears a selection it hides and disables actions'
        $ViewSearch.Text='no such version'
        Assert-Test ($ViewEmpty.Visible -and -not $ViewList.Visible -and $ViewCount.Text -eq 'Showing 0 of 4 versions' -and $ViewHint.Text -like 'None selected*') 'empty state replaces the list and disables actions'
        $ViewReset.PerformClick()
        Assert-Test ($ViewList.Visible -and -not $ViewEmpty.Visible -and $ViewSort.SelectedIndex -eq 0 -and $ViewStatus.SelectedIndex -eq 0) 'reset restores the list, status and sort order'
        $ViewSort.SelectedIndex=1; $ViewList.Items[0].Selected=$true; $ViewList.Items[2].Selected=$true
        $CompareBtn.PerformClick()
        Assert-Test ($Captured.Arguments[2] -like "*$First*" -and $Captured.Arguments[3] -like "*$Third*") 'comparison runs older to newer when sorted oldest first'
        Assert-Test ($Captured.Title -eq 'Resume Manager - Text Comparison (Public)' -and $Captured.Text -eq 'Made-up comparison' -and $Captured.Guidance -like 'Public variant: Older (*Newer (*') 'comparison passes the selected variant and unchanged diff with chronological guidance'
        $VariantBox.SelectedItem='Private'; $CompareBtn.PerformClick()
        Assert-Test ($Captured.Title -eq 'Resume Manager - Text Comparison (Private)' -and $Captured.Arguments[2] -like "*$First*$PrivateName" -and $Captured.Arguments[3] -like "*$Third*$PrivateName" -and $Captured.Guidance -like 'Private variant: Older (*Newer (*') 'private comparison remains same-variant and accurately labeled'
        $ViewReset.PerformClick(); $ViewList.SelectedItems.Clear(); $ViewSearch.Text='internship'; $ViewList.Items[0].Selected=$true
        $Typist=New-Object Windows.Forms.Timer; $Typist.Interval=100
        $Typist.Add_Tick({
            $Entry=@([Windows.Forms.Application]::OpenForms | Where-Object {$_.Text -eq 'Label Version'}) | Select-Object -First 1
            if(-not $Entry){return}; $Typist.Stop(); $Parts=@(Controls $Entry)
            @($Parts | Where-Object {$_ -is [Windows.Forms.TextBox]})[0].Text='Renamed role'
            @($Parts | Where-Object {$_.Text -eq 'Save'})[0].PerformClick()
        })
        $Typist.Start(); try{$LabelBtn.PerformClick()}finally{$Typist.Stop();$Typist.Dispose()}
        Assert-Test ($ViewList.Items.Count -eq 0 -and $ViewEmpty.Visible -and -not $LabelBtn.Enabled) 'a changed label is re-filtered immediately and disables actions'
        $ViewSearch.Text='renamed'
        Assert-Test ((& $Listed) -eq $Third -and $ViewList.Items[0].SubItems[1].Text -eq 'Renamed role') 'the new label is searchable and shown in its row'
        $Window.Size=$Window.MinimumSize; $Window.PerformLayout()
        Assert-Test ($ViewList.Height -ge 60 -and $ViewSearch.Width -ge 60) 'history stays usable at its minimum size'
        Assert-Test ($Captured.Opened -eq 0) 'filtering, sorting, labels and comparison never open a file'
    }
    $WasBusy=$script:OperationBusy; $script:OperationBusy=$true
    try{
        Inspect-Dialog {Show-HistoryDialog $Form} {
            param($Window,$All)
            $Find={param([string]$Wanted) @($All | Where-Object {$_.AccessibleName -eq $Wanted})[0]}
            $ViewList=& $Find 'Archived resume versions'; $ViewHint=& $Find 'Selection status'
            $ViewList.Items[1].Selected=$true
            Assert-Test ((& $Find 'Open Public PDF').Enabled -and (& $Find 'Label Version').Enabled -and -not (& $Find 'Restore as New Version').Enabled -and $ViewHint.Text -like '*busy*') 'busy state disables restore while keeping open and label enabled'
        }
    }finally{$script:OperationBusy=$WasBusy}
    Assert-Test ((Tree-Hashes $UpdatesDir) -eq $Before -and (Get-VersionNotes $Root).$Third -eq 'Renamed role') 'history view changes labels only, never archives'
}
function Test-ComparisonDialog {
    $DiffText = "--- older`n+++ newer`n@@ -1 +1 @@`n-Removed synthetic line`n+Added synthetic line " + ('word ' * 30).TrimEnd()
    $ExpectedText = $DiffText.Replace("`n","`r`n")
    $Guidance = "Public variant: Older (Jan 1, 2031 - 1:00:00 AM) -> Newer (Mar 3, 2031 - 3:00:00 AM)`r`nBody text only, including tables. Not images, formatting, headers, or layout. Use PDF previews for visual comparison."
    Inspect-Dialog {Show-ReadOnlyText $Form 'Resume Manager - Text Comparison (Public)' $DiffText $Guidance} {
        param($Window,$All)
        $Find={param([string]$Wanted) @($All | Where-Object {$_.AccessibleName -eq $Wanted})[0]}
        $Summary=& $Find 'Comparison summary'
        $Box=& $Find 'Resume Manager - Text Comparison (Public)'
        $Wrap=& $Find 'Wrap long lines'
        $CloseBtn=& $Find 'Close'
        Assert-Test ($Window.Text -eq 'Resume Manager - Text Comparison (Public)' -and $Summary -and $Summary.Text -like '*Public variant*' -and $Summary.Text -like '*Older (*' -and $Summary.Text -like '*Newer (*' -and $Summary.Text -like '*Body text only*') 'comparison dialog shows variant, older/newer dates, and body-only caveat'
        Assert-Test ($Box -is [Windows.Forms.TextBox] -and $Box.Multiline -and $Box.ReadOnly -and $Box.WordWrap -and $Box.ScrollBars -eq 'Vertical' -and $Box.Text -eq $ExpectedText) 'comparison dialog uses read-only multiline control wrapped by default with exact diff text'
        Assert-Test ($Wrap -is [Windows.Forms.CheckBox] -and $Wrap.Checked -and $Wrap.AccessibleName -eq 'Wrap long lines') 'comparison dialog defaults to wrap enabled with accessible toggle'
        $Wrap.Checked=$false
        Assert-Test (-not $Box.WordWrap -and $Box.ScrollBars -eq 'Both' -and $Box.Text -eq $ExpectedText) 'turning wrap off enables horizontal scrolling without changing diff text'
        $Wrap.Checked=$true
        Assert-Test ($Box.WordWrap -and $Box.ScrollBars -eq 'Vertical') 'turning wrap back on restores vertical-only scrolling'
        Assert-Test ($CloseBtn -is [Windows.Forms.Button] -and $CloseBtn.Text -eq '&Close' -and $Window.CancelButton -eq $CloseBtn) 'comparison dialog exposes Close button bound to Esc'
        $Window.Size=$Window.MinimumSize; $Window.PerformLayout()
        Assert-Test ($Box.Height -ge 80 -and $Summary.Width -le $Summary.Parent.ClientSize.Width -and $Summary.Height -ge $Summary.GetPreferredSize((New-Object Drawing.Size($Summary.Width,0))).Height -and $CloseBtn.Visible -and $Wrap.Visible) 'comparison remains readable and closable at minimum window size'
    }
}
Test-HistoryFilter
$Workflow=Join-Path $PSScriptRoot 'resume_update_workflow.ps1'
$Stamp=Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
& $Workflow -SourcePath $Source -ConfigPath $Config -Timestamp $Stamp | Out-Null
& $Workflow -SourcePath $Source -ConfigPath $Config -Timestamp $Stamp | Out-Null
. (Join-Path $PSScriptRoot 'Resume Manager.ps1') -LoadOnly -ConfigPath $Config
$script:SessionRoot=Join-Path $TestRoot 'Sessions'
try{
    $Timer.Stop(); $Form.Show(); $Form.PerformLayout()
    Assert-Test ((Count-Versions) -eq 2) 'same-second saves create distinct complete folders'
    Assert-Test ($EditPrivateButton.Enabled -and $EditPublicButton.Enabled) 'valid existing setup reaches enabled edit buttons'
    Inspect-Dialog {Show-StartupRecovery ([pscustomobject]@{Kind='Setup';Message='Choose setup';Details=''}) | Out-Null} {param($Window,$All) Assert-Test (@($All | Where-Object {$_.Text -eq 'Locate existing settings'}).Count -eq 1) 'missing settings has Locate existing settings'; Assert-Test (@($All | Where-Object {$_.Text -eq 'Create new setup'}).Count -eq 1) 'first-run setup is an explicit separate action'}
    $OnePolicy=Join-Path $SettingsDir 'single-value.local.json'
    Inspect-Dialog {Show-SettingsDialog $OnePolicy $Form | Out-Null} {
        param($Window,$All)
        @($All | Where-Object {$_.AccessibleName -eq 'Resume data folder'})[0].Text=Join-Path $TestRoot 'Single Policy'
        @($All | Where-Object {$_.AccessibleName -eq 'Python executable'})[0].Text=$PythonExe
        @($All | Where-Object {$_.AccessibleName -eq 'Starting DOCX (optional for existing data)'})[0].Text=$Source
        @($All | Where-Object {$_.Text -eq 'Read contact details'})[0].PerformClick()
        $Contacts=@($All | Where-Object {$_ -is [Windows.Forms.CheckedListBox]})[0]
        $Contacts.SetItemChecked(0,$true);$Contacts.SetItemChecked($Contacts.Items.Count-1,$true)
        @($All | Where-Object {$_.Text -eq 'I reviewed the public contact details'})[0].Checked=$true
        @($All | Where-Object {$_.Text -eq '&Save and finish'})[0].PerformClick()
        if(-not (Test-Path -LiteralPath $OnePolicy)){throw 'Single-value setup failed'}
        $Policy=Get-Content -LiteralPath $OnePolicy -Raw -Encoding UTF8 | ConvertFrom-Json
        Assert-Test ($Policy.PrivateOnly -is [array] -and $Policy.PrivateOnly.Count -eq 1) 'one private detail stays a JSON array in actual setup'
    }
    $BeforeConfig=Get-Content -LiteralPath $Config -Raw -Encoding UTF8
    Save-LocalSettings $Config $Fixture -BackupSettings
    Assert-Test (@(Get-ChildItem -LiteralPath (Join-Path $SettingsDir 'Settings Backups') -File).Count -eq 1) 'previous valid settings backed up'
    Assert-Test ((Get-Content -LiteralPath $Config -Raw -Encoding UTF8 | ConvertFrom-Json).Extra -eq $Fixture.Extra) 'unknown UTF8 settings preserved'
    $ArchivesBefore=Tree-Hashes $UpdatesDir; $CurrentBefore=Tree-Hashes $CurrentDir; $WebsiteBefore=(Get-FileHash $WebsitePublic).Hash
    $First=@(Get-ArchiveDirectories $UpdatesDir)|Select-Object -First 1
    $ExportDir=Join-Path $TestRoot 'Exports';[void][IO.Directory]::CreateDirectory($ExportDir)
    foreach($Kind in @('Private','Public')){foreach($Format in @('PDF','DOCX')){
        $Target=Join-Path $ExportDir ($Kind+'.'+$Format.ToLower())
        $Review=Export-ResumeCopy $First.FullName $Kind $Format $Target
        $Name=if($Kind -eq 'Public'){$PublicName}else{$PrivateName};$Original=Join-Path $First.FullName ([IO.Path]::ChangeExtension($Name,$Format.ToLower()))
        Assert-Test ((Get-FileHash $Target).Hash -eq (Get-FileHash $Original).Hash) ($Kind+' '+$Format+' export is byte-identical')
    }}
    Assert-Fails {Export-ResumeCopy $First.FullName Public DOCX (Join-Path $ExportDir 'Public.docx')} 'overwrite requires explicit permission'
    Assert-Fails {Export-ResumeCopy $First.FullName Public DOCX $CurrentPublic -Overwrite} 'export cannot replace Current'
    Assert-Fails {Export-ResumeCopy $First.FullName Public DOCX (Join-Path $ExportDir 'CON.docx')} 'reserved Windows filename rejected'
    Set-VersionNote $Root $First.Name ('Added test '+[char]0xE9)
    Assert-Test ((Get-VersionNotes $Root).($First.Name) -match 'Added test') 'UTF8 label round-trip outside archive'
    $Diff=((Invoke-ResumePython $PythonExe @($VariantScript,'--compare-text',(Join-Path $First.FullName $PublicName),(Join-Path $First.FullName $PublicName))) -join "`n")|ConvertFrom-Json
    Assert-Test ($Diff -eq 'No body text changes.') 'unchanged text comparison'
    Inspect-Dialog {Show-ExportDialog $Form} {param($Window,$All) $Choices=@($All | Where-Object {$_ -is [Windows.Forms.ComboBox]});Assert-Test ($Choices[1].SelectedItem -eq 'Public' -and $Choices[2].SelectedItem -eq 'PDF') 'export defaults to public PDF'}
    Inspect-Dialog {Show-HistoryDialog $Form} {param($Window,$All) $List=@($All | Where-Object {$_ -is [Windows.Forms.ListView]})[0];Assert-Test ($List.MultiSelect -and $List.Columns[1].Text -eq 'Label') 'history supports labels and two-version comparison'}
    Test-HistoryView
    Test-ComparisonDialog
    Assert-Test ((Tree-Hashes $UpdatesDir) -eq $ArchivesBefore -and (Tree-Hashes $CurrentDir) -eq $CurrentBefore -and (Get-FileHash $WebsitePublic).Hash -eq $WebsiteBefore) 'export, notes, comparison and cancellation never mutate documents'
    $Link=Join-Path $TestRoot 'Resume Test.lnk';Update-DesktopShortcut $Link;Update-DesktopShortcut $Link
    $Shell=New-Object -ComObject WScript.Shell;$Shortcut=$Shell.CreateShortcut($Link)
    Assert-Test ($Shortcut.Arguments.Contains('"'+$Config+'"') -and $Shortcut.Arguments.Contains('-STA') -and $Shortcut.Description.Contains($script:ProgramVersion)) 'shortcut quotes Unicode/spaces and current version/settings'
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Shortcut);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Shell)
    Assert-Test (@(Get-ChildItem -LiteralPath (Join-Path $SettingsDir 'Shortcut Backups') -File).Count -eq 1) 'old desktop shortcut is backed up'
    $Timer.Start()
    foreach($Kind in @('Private','Public')){
        $Before=Count-Versions;Start-EditSession $Kind;$script:Word.Visible=$false
        Add-TestText ('Test '+$Kind+' edit');Pump-Until {$StatusValue.Text -eq 'Unsaved changes in Word'}
        Assert-Test (-not $ProfilesButton.Enabled -and -not $RecoveryButton.Enabled) 'profile switching and recovery blocked during editing'
        Assert-Fails {Set-ActiveProfile $Config} 'programmatic profile switching is also blocked'
        $script:WordDocument.Save();Pump-Until {$null -ne $script:ArchiveProcess}
        if($Kind -eq 'Public'){
            Add-TestText 'Newer unsaved text';Pump-Until {$StatusValue.Text -eq 'Unsaved changes in Word'}
            Pump-Until {$null -eq $script:ArchiveProcess}
            Assert-Test ($StatusValue.Text -eq 'Unsaved changes in Word') 'earlier snapshot completion does not hide newer unsaved text'
            $script:WordDocument.Save()
        }
        Pump-Until {$null -eq $script:ArchiveProcess -and $StatusValue.Text -like 'Both versions saved at*'}
        $Count=Count-Versions;$script:WordDocument.Save();$script:WordDocument.Save();$script:WordDocument.Save();Pump-Seconds 4
        Assert-Test ((Count-Versions) -eq $Count -and $Count -gt $Before) ($Kind+' edits saved while Word open; repeated saves deduplicated')
        $script:WordDocument.Close($false);Pump-Until {-not $script:SessionActive}
        Assert-Test ((Count-Versions) -eq $Count) 'close after successful save is deduplicated'
    }
    Start-EditSession Public;$script:Word.Visible=$false;$Count=Count-Versions;$script:WordDocument.Close($false);Pump-Until {-not $script:SessionActive};Assert-Test ((Count-Versions) -eq $Count) 'unchanged close creates no archive'
    $Timer.Stop()
    $Newest=@(Get-ArchiveDirectories $UpdatesDir)|Select-Object -First 1
    Assert-Test ((Get-FileHash $CurrentPublic).Hash -eq (Get-FileHash (Join-Path $Newest.FullName $PublicName)).Hash -and (Get-FileHash $CurrentPrivate).Hash -eq (Get-FileHash (Join-Path $Newest.FullName $PrivateName)).Hash) 'Current pair matches newest archive'
    Assert-Test ((Get-FileHash $WebsitePublic).Hash -eq (Get-FileHash $CurrentPublic).Hash) 'website matches newest public DOCX byte-for-byte'
    $Review=((Invoke-ResumePython $PythonExe @($VariantScript,'--review',$Newest.FullName,'--config',$ConfigPath)) -join "`n") | ConvertFrom-Json
    Assert-Test ($Review.PrivatePages -eq 1 -and $Review.PublicPages -eq 1) 'both synthetic resumes remain one page'
    $Changed=((Invoke-ResumePython $PythonExe @($VariantScript,'--compare-text',(Join-Path $First.FullName $PublicName),$CurrentPublic)) -join "`n")|ConvertFrom-Json
    Assert-Test ($Changed -match 'Test Private edit' -and $Changed -match 'Test Public edit') 'text diff shows both propagated edits'
    $RecoverDir=Join-Path $SessionRoot 'interrupted';[void][IO.Directory]::CreateDirectory($RecoverDir);$RecoverSource=Join-Path $RecoverDir 'saved.docx';[IO.File]::Copy($CurrentPublic,$RecoverSource,$false)
    Save-LocalSettings (Join-Path $RecoverDir 'session.local.json') ([pscustomobject]@{SettingsPath=$Config;DataRoot=$Root;Kind='public';WorkingPath=$RecoverSource;LastArchivedHash='old'})
    $Copies=@(Get-RecoverableCopies);Assert-Test ($Copies.Count -eq 1 -and $Copies[0].Kind -eq 'public') 'saved working copy can be located with profile and variant'
    $RecoveryHash=(Get-FileHash $RecoverSource).Hash;$Count=Count-Versions;Recover-ResumeCopy $RecoverSource $Form
    Assert-Test ((Count-Versions) -eq $Count+1 -and (Get-FileHash $RecoverSource).Hash -eq $RecoveryHash) 'recovery archives a new pair and retains source'
    $Profile2=Join-Path $SettingsDir 'developer.local.json';$Second=$Fixture|ConvertTo-Json|ConvertFrom-Json;$Second.DataRoot=Join-Path $TestRoot 'Developer';$Second.WebsitePublicPath='';Save-LocalSettings $Profile2 $Second
    & $Workflow -SourcePath $Source -ConfigPath $Profile2 | Out-Null
    $script:ProfileEntries+=[pscustomobject]@{Name='Developer';SettingsPath=$Profile2}
    Assert-Fails {Assert-ProfileRoot (Join-Path $Fixture.DataRoot 'Child') $Profile2} 'overlapping profile roots rejected'
    $GeneralBefore=Tree-Hashes $Fixture.DataRoot;$WebsiteBefore=(Get-FileHash $WebsitePublic).Hash
    Set-ActiveProfile $Profile2;Save-ProfileRegistry
    Assert-Test ($ProfileCaption.Text -eq 'Profile: Developer' -and -not $WebsitePublic) 'profile has independent files and website disabled'
    Assert-Test (@(Get-RecoverableCopies).Count -eq 0) 'recovery copies do not cross profiles'
    Set-VersionNote $Root (@(Get-ArchiveDirectories $UpdatesDir)[0].Name) 'Developer only'
    $Timer.Start();Start-EditSession Public;$script:Word.Visible=$false;Add-TestText 'Developer only edit';$script:WordDocument.Save();Pump-Until {$null -eq $script:ArchiveProcess -and $StatusValue.Text -like 'Both versions saved at*'};$script:WordDocument.Close($false);Pump-Until {-not $script:SessionActive};$Timer.Stop()
    Assert-Test ((Tree-Hashes $Fixture.DataRoot) -eq $GeneralBefore -and (Get-FileHash $Fixture.WebsitePublicPath).Hash -eq $WebsiteBefore) 'profile edit and note do not touch General or its website'
    Set-ActiveProfile $Config;Save-ProfileRegistry
    Assert-Test ($ProfileCaption.Text -eq 'Profile: General') 'existing resume switches back without import or migration'
    Inspect-Dialog {Show-AboutDialog $Form} {param($Window,$All) Assert-Test (@($All | Where-Object {$_.Text -match ('Resume Manager '+[regex]::Escape($script:ProgramVersion))}).Count -gt 0) 'About displays single-source version'}
    Assert-Test ($script:ProgramVersion -and -not $ErrorPanel.Visible) 'final manager is ready without errors'
    $Form.PerformLayout();$Bitmap=New-Object Drawing.Bitmap($Form.Width,$Form.Height);try{$Form.DrawToBitmap($Bitmap,(New-Object Drawing.Rectangle(0,0,$Form.Width,$Form.Height)));$Bitmap.Save((Join-Path $TestRoot 'manager.png'))}finally{$Bitmap.Dispose()}
    Write-Output ('ALL FEATURE CHECKS PASSED. Synthetic QA retained at: '+$TestRoot)
}finally{
    $Timer.Stop();if($script:WordDocument){try{$script:WordDocument.Close($false)}catch{}};Release-WordObjects
    $Form.Dispose();$Timer.Dispose();try{$Mutex.ReleaseMutex()}catch{};$Mutex.Dispose()
}
