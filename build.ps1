param([switch]$Setup,[switch]$LocalEsi,[ValidateSet('Debug','Release')]$Configuration='Release')
$ErrorActionPreference='Stop'
$PSNativeCommandUseErrorActionPreference=$true
Set-Location $PSScriptRoot
if($Setup -and $Configuration -ne 'Release'){throw 'Release'}
$version=[regex]::Match((Get-Content Version.cs -Raw),'Version = "(\d+\.\d+\.\d+)"').Groups[1].Value
if(!$version){throw 'Version.cs'}
$env:RUNNER_TEMP=$env:TEMP=$env:TMP=[IO.Directory]::CreateDirectory((Join-Path (Split-Path $PSScriptRoot) '.temp\WenHeng')).FullName
$out=[IO.Directory]::CreateDirectory("$PSScriptRoot\bin\$Configuration").FullName
$payload=[IO.Directory]::CreateTempSubdirectory('payload-').FullName
try{
$csc="$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$flags=@('/nologo','/codepage:65001','/r:Microsoft.CSharp.dll','/r:System.Xml.dll','/resource:text.yaml,text.yaml')
Add-Type -AssemblyName System.Drawing
$source=[Drawing.Image]::FromFile("$PSScriptRoot\Resources\WenHeng.png")
$sizes=16,20,24,32,40,48,64,96,128,256
$writer=[IO.BinaryWriter]::new([IO.File]::Create("$out\WenHeng.ico"))
try{
$writer.Write([uint16]0)
$writer.Write([uint16]1)
$writer.Write([uint16]$sizes.Count)
$offset=6+16*$sizes.Count
foreach($size in $sizes){
$bmp=[Drawing.Bitmap]::new($size,$size)
$g=[Drawing.Graphics]::FromImage($bmp)
$g.InterpolationMode='HighQualityBicubic'
$g.PixelOffsetMode='HighQuality'
$g.DrawImage($source,0,0,$size,$size)
$g.Dispose()
$stream=[IO.MemoryStream]::new()
$bmp.Save($stream,[Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
if($size -eq 16){[IO.File]::WriteAllBytes("$out\WenHeng.png",$stream.ToArray())}
$writer.Write([byte]($size%256))
$writer.Write([byte]($size%256))
$writer.Write([uint16]0)
$writer.Write([uint16]1)
$writer.Write([uint16]32)
$writer.Write([uint32]$stream.Length)
$writer.Write([uint32]$offset)
$next=$writer.BaseStream.Position
$writer.BaseStream.Position=$offset
$writer.Write($stream.ToArray())
$offset+=$stream.Length
$writer.BaseStream.Position=$next
$stream.Dispose()
}
}finally{$writer.Dispose();$source.Dispose()}
$flags+="/win32icon:$out\WenHeng.ico"
$flags+="/resource:$out\WenHeng.png,WenHeng.png"
if($Configuration -eq 'Release'){$flags+='/optimize+'}else{$flags+='/debug+'}
foreach($item in Get-Item Resources/ribbon.xml,Resources/guide.txt){$flags+="/resource:$($item.FullName),$($item.Name)"}
$lib=@('/r:System.Windows.Forms.dll','/r:System.Drawing.dll',"/r:$env:windir\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL","/r:$env:windir\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll",'/resource:Resources\checked.dotx,blank.dotx')
foreach($item in Get-Item Resources/styles.txt,Resources/images.txt,Resources/partnew.txt,Resources/standard.html,Resources/pg*.png,Resources/images/*.png){$lib+="/resource:$($item.FullName),$($item.Name)"}
& $csc @flags @lib /target:library "/out:$payload\WenHeng.Word.dll" Version.cs text.cs Core\core.cs Core\actions.cs Core\smart.cs Core\layout.cs ui.cs
$refs=$lib[0..3]
& $csc @flags @refs /target:exe "/out:$payload\WenHeng.exe" "/r:$payload\WenHeng.Word.dll" Version.cs text.cs Core\Registration.cs Cli.cs
foreach($name in 'WenHeng.exe','WenHeng.Word.dll'){
if((Get-Item "$payload\$name").VersionInfo.ProductVersion -ne $version){throw $name}}
Copy-Item "$payload\*" $out -Force
if($Setup){
$builder=if($LocalEsi){'..\EricSoftInstaller\build-setup.ps1'}else{'installer\installer.ps1'}
& $builder -Config "$PSScriptRoot\installer\installer.yaml" -PayloadPath $payload -DestinationPath "$out\WenHeng_Setup_$version.exe"
}
}finally{
if((Split-Path $payload -Parent) -eq $env:RUNNER_TEMP -and (Split-Path $payload -Leaf) -like 'payload-*'){
Remove-Item -LiteralPath $payload -Recurse -Force
}
}
