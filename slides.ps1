param([string]$PythonExe = 'python')
$ErrorActionPreference='Stop'
$lib=Join-Path $PSScriptRoot 'slides'
New-Item -ItemType Directory -Force $lib | Out-Null
$artifacts=@(
    'org/apache/poi:poi:5.4.1','org/apache/poi:poi-scratchpad:5.4.1','org/apache/poi:poi-ooxml:5.4.1',
    'org/apache/poi:poi-ooxml-lite:5.4.1','org/apache/xmlbeans:xmlbeans:5.3.0',
    'org/apache/commons:commons-compress:1.27.1','commons-io:commons-io:2.18.0',
    'org/apache/commons:commons-collections4:4.4','org/apache/commons:commons-math3:3.6.1',
    'org/apache/logging/log4j:log4j-api:2.24.3','commons-codec:commons-codec:1.18.0',
    'com/zaxxer:SparseBitSet:1.3','com/github/virtuald:curvesapi:1.08','org/apache/commons:commons-lang3:3.17.0'
)
foreach ($artifact in $artifacts) {
    $group,$name,$version=$artifact.Split(':')
    $jar="$name-$version.jar"
    $target=Join-Path $lib $jar
    if(Test-Path $target){continue}
    $url="$group/$name/$version/$jar"
    try {Invoke-WebRequest "https://repo.maven.apache.org/maven2/$url" -OutFile $target -TimeoutSec 60}
    catch {Invoke-WebRequest "https://maven.aliyun.com/repository/central/$url" -OutFile $target -TimeoutSec 60}
}
& javac -encoding UTF-8 -cp "$lib/*" -d $lib "$PSScriptRoot/Slides.java"
if($LASTEXITCODE){exit $LASTEXITCODE}
& $PythonExe "$PSScriptRoot/pack_slides.py"
if ($LASTEXITCODE) {exit $LASTEXITCODE}
