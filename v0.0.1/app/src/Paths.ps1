$script:YakuAppRoot=[IO.Path]::GetDirectoryName($PSScriptRoot)
function Set-YakuAppRoot([string]$Path){$script:YakuAppRoot=[IO.Path]::GetFullPath($Path)}
function Get-YakuAppRoot { $script:YakuAppRoot }
function Get-YakuDataDir {
    $dir=$env:YAKULINGO_V0_DATA_ROOT
    if(!$dir){$dir=[IO.Path]::Combine([Environment]::GetFolderPath('LocalApplicationData'),'YakuLingo\v0')}
    [IO.Directory]::CreateDirectory($dir).FullName
}
function Publish-YakuFile($TempPath,$Destination) {
    if([IO.File]::Exists($Destination)){
        [IO.File]::Replace($TempPath,$Destination,[NullString]::Value)
    }else{[IO.File]::Move($TempPath,$Destination)}
}
function Save-YakuData([string]$Name,[string]$Value) {
    $path=Join-Path (Get-YakuDataDir) $Name
    $part=$path+'.'+[guid]::NewGuid().ToString('N')+'.tmp'
    try{
        [IO.File]::WriteAllText($part,$Value,[Text.Encoding]::UTF8)
        Publish-YakuFile $part $path
    }finally{[IO.File]::Delete($part)}
}

function Assert-YakuPlainPath([string]$Path){
    $dir=[IO.DirectoryInfo]::new($Path)
    while($dir){
        if($dir.Exists -and ($dir.Attributes -band [IO.FileAttributes]::ReparsePoint)){throw 'reparse_path'}
        $dir=$dir.Parent
    }
}
