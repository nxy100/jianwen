param([switch]$Verify)
$ErrorActionPreference='Stop'
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$references=foreach($name in 'PresentationCore','PresentationFramework','WindowsBase'){
    '/reference:'+(Join-Path "$framework\WPF" "$name.dll")
}
$references+= '/reference:System.Xaml.dll','/reference:System.Xml.Linq.dll',('/reference:'+(Join-Path $framework 'System.IO.Compression.dll'))
& "$PSScriptRoot\restore.ps1"
$references+='/reference:System.Data.dll','/reference:System.Drawing.dll',"/resource:$PSScriptRoot\obj\managed.zip,managed.zip"
$references+="/reference:PdfEngine=$PSScriptRoot\obj\PdfSharp-gdi.dll"
$sources=@("$PSScriptRoot\Version.cs","$PSScriptRoot\WordFile.cs","$PSScriptRoot\Editor.cs","$PSScriptRoot\Engine.cs","$PSScriptRoot\Office.cs")
$sources+="$PSScriptRoot\ContinuousPdf.cs","$PSScriptRoot\WordCompatibility.cs","$PSScriptRoot\SheetFormats.cs","$PSScriptRoot\SheetObjects.cs"
$references+="/reference:$PSScriptRoot\obj\ExcelDataReader.dll"
$sources+="$PSScriptRoot\CsvFile.cs","$PSScriptRoot\LegacyWorkbook.cs"
$sources+="$PSScriptRoot\PdfReader.cs","$PSScriptRoot\PdfNotes.cs","$PSScriptRoot\WorkbookEditor.cs","$PSScriptRoot\LegacyText.cs"
$references+="/reference:$framework\System.Runtime.dll","/reference:$framework\System.Runtime.WindowsRuntime.dll"
foreach ($namespace in 'Foundation','Data','Storage','Graphics') {
    $references+="/reference:$env:WINDIR\System32\WinMetadata\Windows.$namespace.winmd"
}
$sources+="$PSScriptRoot\SlideReader.cs","$PSScriptRoot\WorkbookReader.cs"
$sources+="$PSScriptRoot\OfficeStorage.cs","$PSScriptRoot\LegacySlides.cs","$PSScriptRoot\SlideDrawing.cs"
$references+="/win32icon:$PSScriptRoot\Jianwen.ico","/resource:$PSScriptRoot\Jianwen.ico,Jianwen.ico"
$kind='winexe'
$entry='Program'
$suffix='Jianwen'
if($Verify){
    $references+='/debug:full'
    $sources+="$PSScriptRoot\Verify.cs"
    $kind='exe'
    $entry='Verify'
    $suffix='VerifyJianwen'
}
& "$framework\csc.exe" /nologo /codepage:65001 /platform:anycpu /optimize+ "/target:$kind" "/main:$entry" "/out:$PSScriptRoot\$suffix.exe" "/resource:$PSScriptRoot\Editor.xaml,Editor.xaml" @references @sources
exit $LASTEXITCODE
