param([switch]$Staged, [switch]$History, [switch]$WorkingTree, [switch]$ListFiles, [switch]$SelfTest, [string]$ZipPath)
$ErrorActionPreference = 'Stop'
Set-Location (Split-Path -Parent $PSScriptRoot)
$Allowed = @('.gitignore','.gitattributes','README.md','Resume Manager.cmd','requirements.txt','settings.example.json',
    'Scripts/Resume Manager.ps1','Scripts/resume_settings.ps1','Scripts/resume_update_workflow.ps1',
    'Scripts/update_resume_projects.py','Scripts/check_repository.ps1','Scripts/test_resume_program.py',
    '.githooks/pre-commit','.githooks/pre-push')
$Allowed += @('Scripts/manager_dialogs.ps1','Scripts/package_program.ps1','LICENSE')
$Allowed += 'Scripts/test_manager_features.ps1'
$Allowed += 'Scripts/test_resume_settings.ps1'
$Allowed += @('CHANGELOG.md','CONTRIBUTING.md','SECURITY.md','docs/USER_GUIDE.md',
    'docs/images/workflow.svg','docs/images/setup.svg','docs/images/export.svg','.github/ISSUE_TEMPLATE/bug_report.md')
if($ListFiles){$Allowed;return}
function Get-SvgReadableContent([string]$Content) {
    # ponytail: static diagram shapes only; review new tags/attributes before extending this allowlist.
    $Settings=New-Object Xml.XmlReaderSettings; $Settings.DtdProcessing='Prohibit'; $Settings.XmlResolver=$null
    $Reader=[Xml.XmlReader]::Create((New-Object IO.StringReader($Content)),$Settings)
    $Xml=New-Object Xml.XmlDocument; $Xml.XmlResolver=$null
    try{$Xml.Load($Reader)}finally{$Reader.Dispose()}
    if($Xml.DocumentElement.LocalName -ne 'svg' -or $Xml.SelectNodes('//processing-instruction()').Count){throw 'Only static SVG documentation is allowed.'}
    $Geometry=@('width','height','viewBox','x','y','rx','cx','cy','r','d','stroke-width','font-size')
    $Attributes=$Geometry+@('role','aria-labelledby','id','font-family','fill','font-weight','stroke','text-anchor')
    $Readable=@($Xml.SelectNodes('//text() | //comment()') | ForEach-Object {$_.InnerText})
    foreach($Element in $Xml.SelectNodes('//*')){
        if($Element.NamespaceURI -ne 'http://www.w3.org/2000/svg' -or $Element.LocalName -notin @('svg','title','desc','rect','g','text','circle','path')){throw 'Unsupported or active SVG element.'}
        foreach($Attribute in $Element.Attributes){
            if($Attribute.Name -eq 'xmlns' -and $Attribute.Value -eq 'http://www.w3.org/2000/svg'){continue}
            if($Attribute.NamespaceURI -or $Attributes -cnotcontains $Attribute.Name){throw 'Unsupported or active SVG attribute.'}
            if($Geometry -ccontains $Attribute.Name){
                $Pattern=if($Attribute.Name -eq 'd'){'[^MLHVQZmlhvqz0-9\s.,+-]'}else{'[^0-9\s.,+-]'}
                if($Attribute.Value -match $Pattern -or $Attribute.Value -match '\d{5,}'){throw 'Invalid or oversized SVG geometry.'}
            }else{$Readable+=$Attribute.Value}
        }
    }
    return ($Readable -join "`n")
}
function Check-Content([string]$Name,[string]$Content) {
    if ($Allowed -cnotcontains $Name) { throw "Blocked non-program file: $Name" }
    if ($Content -match '(?i)(?<![a-z0-9])[a-z]:[\\/]') { throw "Blocked machine-specific path in $Name" }
    foreach ($Email in [regex]::Matches($Content, '(?i)[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}')) {
        if ($Email.Value -notmatch '(?i)@example\.(com|org|net)$') { throw "Blocked non-example email in $Name" }
    }
    $NumberContent=if($Name.EndsWith('.svg')){Get-SvgReadableContent $Content}else{$Content}
    foreach ($Number in [regex]::Matches($NumberContent, '(?<![-\d])\+?\d[\d .()-]{5,}\d(?!\d)')) {
        $Digits = $Number.Value -replace '\D',''
        if ($Digits.Length -ge 7 -and $Digits -notmatch '^0+$') { throw "Blocked possible personal phone number in $Name" }
    }
}
function Check-Tree([string]$Revision) {
    $Names = if($Revision -eq 'WORKTREE'){@($Allowed | Where-Object {Test-Path -LiteralPath $_ -PathType Leaf})} elseif ($Revision -eq '') { @(git ls-files) } else { @(git ls-tree -r --name-only $Revision) }
    if ($Revision -ne 'WORKTREE' -and $LASTEXITCODE -ne 0) { throw 'Cannot list Git files.' }
    foreach ($Name in $Names) {
        if($Revision -eq 'WORKTREE'){$Content=Get-Content -LiteralPath $Name -Raw}
        else{$Content = (git show "${Revision}:$Name") -join "`n"; if ($LASTEXITCODE -ne 0) { throw "Cannot inspect Git blob: $Name" }}
        Check-Content $Name $Content
    }
}
try {
    if($SelfTest){
        $Name='docs/images/workflow.svg'; $Open='<svg xmlns="http://www.w3.org/2000/svg">'; $Close='</svg>'
        Check-Content $Name ($Open+'<path d="M36 551H1044"/><text>public@example.com</text>'+$Close)
        $Phone='555'+'-0100'; $Email='person@'+'mail.test'; $MachinePath='X'+':\Example'
        $Bad=@(('<text>'+$Phone+'</text>'),('<!--'+$Phone+'-->'),('<title>'+$Phone+'</title>'),
            ('<text id="'+$Phone+'">Example</text>'),('<text>'+$Email+'</text>'),('<text>'+$MachinePath+'</text>'),
            '<script/>','<image href="https://example.com/example.png"/>','<rect onclick="run()"/>','<rect width="123456"/>')
        foreach($Body in $Bad){$Rejected=$false;try{Check-Content $Name ($Open+$Body+$Close)}catch{$Rejected=$true};if(-not $Rejected){throw 'Unsafe SVG self-test was accepted.'}}
        $Rejected=$false;try{Check-Content $Name ('<!DOCTYPE svg [<!ENTITY example "synthetic">]>'+$Open+'<text>&example;</text>'+$Close)}catch{$Rejected=$true};if(-not $Rejected){throw 'SVG DTD was accepted.'}
        Write-Output 'Static SVG/privacy self-tests passed.'
    }
    elseif($ZipPath){
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $Archive=[IO.Compression.ZipFile]::OpenRead([IO.Path]::GetFullPath($ZipPath))
        try{
            $Names=@($Archive.Entries | ForEach-Object {$_.FullName})
            if($Names.Count -ne $Allowed.Count -or @(Compare-Object $Allowed $Names).Count){throw 'ZIP does not match the exact program allowlist.'}
            foreach($Entry in $Archive.Entries){
                $Reader=New-Object IO.StreamReader($Entry.Open())
                try{Check-Content $Entry.FullName $Reader.ReadToEnd()}finally{$Reader.Dispose()}
            }
        }finally{$Archive.Dispose()}
    }
    elseif($WorkingTree){
        Check-Tree 'WORKTREE'
    }
    elseif ($Staged) { Check-Tree '' }
    elseif ($History) {
        $Commits = @(git rev-list --all)
        if ($LASTEXITCODE -ne 0) { throw 'Cannot inspect Git history.' }
        foreach ($Commit in $Commits) { Check-Tree $Commit }
    }
    else { Check-Tree 'HEAD' }
    $global:LASTEXITCODE = 0
    Write-Output 'Program-only privacy check passed.'
}
catch { [Console]::Error.WriteLine($_.Exception.Message); exit 1 }
