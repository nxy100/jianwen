# Restore pinned .NET Framework assets into one private resource archive.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$lib=Join-Path $PSScriptRoot 'obj'
New-Item -ItemType Directory -Force -Path $lib | Out-Null
$bundle=Join-Path $lib 'managed.zip'
$temp=Join-Path $lib 'managed.new'
$files=@{}
$output=[IO.File]::Create($temp)
$zip=[IO.Compression.ZipArchive]::new($output,[IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($line in Get-Content -LiteralPath "$PSScriptRoot/packages.lock.txt") {
        $id,$version,$hash=$line.Split(' ')
        $name="$id.$version.nupkg"
        $path=Join-Path $lib $name
        if (!(Test-Path -LiteralPath $path) -or (Get-FileHash $path).Hash -ne $hash) {
            Invoke-WebRequest -UseBasicParsing "https://api.nuget.org/v3-flatcontainer/$id/$version/$name" -OutFile $path -TimeoutSec 90
        }
        if ((Get-FileHash $path).Hash -ne $hash) { throw "SHA-256 mismatch: $id" }
        $package=[IO.Compression.ZipFile]::OpenRead($path)
        try {
            $dlls=$package.Entries | Where-Object { $_.FullName -match '^lib/net46[12]?/[^/]+\.dll$' }
            foreach ($entry in $dlls) {
                if ($id -eq 'pdfsharp-gdi' -and $entry.Name -notin @('PdfSharp-gdi.dll','PdfSharp.Shared.dll','PdfSharp.System.dll','PdfSharp.Cryptography.dll')) { continue }
                if ($files.ContainsKey($entry.Name)) { throw "Duplicate assembly $($entry.Name)" }
                $files[$entry.Name]=$true
                if ($entry.Name -in @('PdfSharp-gdi.dll','ExcelDataReader.dll')) {
                    [IO.Compression.ZipFileExtensions]::ExtractToFile($entry,(Join-Path $lib $entry.Name),$true)
                }
                $source=$entry.Open()
                $dest=$zip.CreateEntry($entry.Name).Open()
                try { $source.CopyTo($dest) } finally { $source.Dispose(); $dest.Dispose() }
            }
            foreach($entry in ($package.Entries | Where-Object { $_.FullName -match '^(LICENSE|THIRD-PARTY-NOTICES)(\.txt)?$' })) {
                $source=$entry.Open()
                $dest=$zip.CreateEntry("$id/$($entry.Name)").Open()
                try { $source.CopyTo($dest) } finally { $source.Dispose(); $dest.Dispose() }
            }
        } finally { $package.Dispose() }
    }
    [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,"$PSScriptRoot/ExcelDataReader-LICENSE.txt","ExcelDataReader-LICENSE.txt") | Out-Null
    [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,"$PSScriptRoot/PDFsharp-LICENSE.txt","PDFsharp-LICENSE.txt") | Out-Null
} finally { $zip.Dispose(); $output.Dispose() }
Move-Item -LiteralPath $temp -Destination $bundle -Force
