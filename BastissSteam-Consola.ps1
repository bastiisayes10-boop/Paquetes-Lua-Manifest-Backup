#requires -Version 5.1
[CmdletBinding()]
param([string]$Registro,[switch]$SoloErrores,[string]$Buscar,[string[]]$Ruta,[string]$Salida = "$env:LOCALAPPDATA\BastissSteam\Informes")
$ErrorActionPreference='Stop'

trap { Write-Host 'No se pudo completar la revisión. Comprobá que puedas abrir el archivo y guardar el informe.' -ForegroundColor Yellow; exit 1 }
if($Registro){
 $file=Get-Item -LiteralPath $Registro
 if($file.PSIsContainer){throw 'Elegí un archivo .jsonl'}
 $seen=@{}; $last=@{}; $count=0; $shown=0; $bad=0; $errors=0; $duplicates=0
 $reader=[IO.StreamReader]::new($file.FullName,[Text.Encoding]::UTF8)
 try{
  while($null -ne ($line=$reader.ReadLine())){
   $count++
   try{
    $e=ConvertFrom-Json -InputObject $line -ErrorAction Stop
    if(!$e.phase -and !$e.estado){throw 'Sin evento'}
   }catch{$bad++;continue}
   $phase=if($e.phase){$e.phase}else{$e.estado}
   $time=if($e.time){$e.time}elseif($e.hora){$e.hora}else{$e.received}
   $key="$($e.device)/$($e.run)"
   if($e.seq -match '^[1-9][0-9]{0,8}$'){
    if(!$seen.ContainsKey($key)){$seen[$key]=[Collections.Generic.HashSet[int]]::new();$last[$key]=0}
    if(!$seen[$key].Add([int]$e.seq)){$duplicates++}
    $last[$key]=[Math]::Max([int]$last[$key],[int]$e.seq)
   }
   $failed=$phase -match 'fall|error|parcial|inesperado|no_guardado'
   if($failed){$errors++}
   if($SoloErrores -and !$failed){continue}
   $fields=@("Fila $count",$time,$phase)
   if($e.device){$fields+="Equipo $($e.device)"}
   if($e.run){$fields+="Intento $($e.run)"}
   if($e.seq){$fields+="Paso $($e.seq)"}
   if($e.item){$fields+="Lote $($e.item)"}
   if($e.file){$fields+="$($e.file):$($e.line)"}
   if($e.linea){$fields+="Línea $($e.linea)"}
   $text=(($fields+@($e.label,$e.detail,$e.ruta,$e.detalle) | Where-Object {$_}) -join ' | ') -replace '[\x00-\x1F]',' '
   if($Buscar -and $text.IndexOf($Buscar,[StringComparison]::OrdinalIgnoreCase) -lt 0){continue}
   $shown++
   if($failed){Write-Host "Se encontró un problema en el paso $count." -ForegroundColor Yellow}
  }
 }finally{$reader.Dispose()}
 $missing=0
 foreach($key in $seen.Keys){$missing+=$last[$key]-$seen[$key].Count}
 Write-Host "Pasos revisados: $count. Coincidencias: $shown. Problemas: $errors. Pasos sin leer: $bad. Repetidos: $duplicates. Faltantes: $missing." -ForegroundColor Cyan
 return
}
Write-Host 'BastissSteam | Diagnóstico local de solo lectura' -ForegroundColor Cyan
$id=[guid]::NewGuid().ToString('N')
[void][IO.Directory]::CreateDirectory($Salida)
$log=Join-Path $Salida "$id.jsonl"
$writer=[IO.StreamWriter]::new($log,$false,[Text.UTF8Encoding]::new($false))
$writer.AutoFlush=$true
$stats=@{Errores=0;Archivos=0;Bibliotecas=0;Omitidos=0}
$seen=@{}
$queue=[Collections.Generic.Queue[string]]::new()
function Registrar($tipo,$rutaLocal,$detalle,$linea=0){
 if($tipo -eq 'Error'){$stats.Errores++}
 $row=[ordered]@{informe=$id;hora=[DateTimeOffset]::Now.ToString('o');estado=$tipo;ruta=$rutaLocal;detalle=$detalle;linea=$linea}
 $writer.WriteLine(($row|ConvertTo-Json -Compress))
 if($tipo -eq 'Biblioteca'){Write-Host "Revisando biblioteca $($stats.Bibliotecas)..."}
 if($tipo -eq 'Resumen'){
  Write-Host "Bibliotecas: $($stats.Bibliotecas) | Archivos revisados: $($stats.Archivos) | Problemas: $($stats.Errores) | Omitidos: $($stats.Omitidos)"
  if(!$stats.Bibliotecas){Write-Host 'No se encontró una biblioteca de Steam accesible.' -ForegroundColor Yellow}
 }
}
function Fallo($err,$lugar){
 Registrar 'Error' $lugar ($err.Exception.Message+' (HRESULT '+$err.Exception.HResult+')') $err.InvocationInfo.ScriptLineNumber
}
function Agregar($dir){
 if(!$dir){return}
 try{
  if($dir -notmatch '^[A-Za-z]:[\\/]'){throw 'Se requiere una ruta local absoluta'}
  $full=[IO.Path]::GetFullPath($dir).TrimEnd('\')
  if(!$seen.ContainsKey($full)){$seen[$full]=$true;$queue.Enqueue($full)}
 }catch{Fallo $_ $dir}
}
try{
 Registrar 'Inicio' '' "BastissSteam Diagnóstico 1.0 | PowerShell $($PSVersionTable.PSVersion) | Solo lectura"
 if($Ruta){foreach($item in $Ruta){Agregar $item}}
 else{
  foreach($key in 'HKCU:\Software\Valve\Steam','HKLM:\SOFTWARE\WOW6432Node\Valve\Steam','HKLM:\SOFTWARE\Valve\Steam'){
   try{if(Test-Path -LiteralPath $key){$v=Get-ItemProperty -LiteralPath $key;Agregar $v.SteamPath;Agregar $v.InstallPath}}catch{Fallo $_ $key}
  }
  foreach($proc in Get-Process -Name steam -ErrorAction SilentlyContinue){try{if($proc.Path){Agregar (Split-Path $proc.Path)}}catch{Fallo $_ 'Proceso Steam'}}
  foreach($disk in [IO.DriveInfo]::GetDrives()){
   if($disk.DriveType -ne 'Fixed' -or !$disk.IsReady){continue}
   foreach($suffix in 'Steam','SteamLibrary','Program Files (x86)\Steam','Program Files\Steam'){
    $candidate=Join-Path $disk.Name $suffix
    try{if(Test-Path -LiteralPath $candidate -PathType Container){Agregar $candidate}}catch{Fallo $_ $candidate}
   }
  }
 }
 while($queue.Count){
  $root=$queue.Dequeue()
  try{
   if(![IO.Directory]::Exists([IO.Path]::GetPathRoot($root))){$stats.Omitidos++;Registrar 'Omitido' $root 'Unidad no disponible';Write-Host 'Una unidad de Steam no está disponible.';continue}
   $apps=Join-Path $root 'steamapps'
   $folder=Get-Item -LiteralPath $apps -Force
   if(!$folder.PSIsContainer){throw 'steamapps no es una carpeta'}
   $stats.Bibliotecas++
   Registrar 'Biblioteca' $root "Espacio libre en bytes $($folder.PSDrive.Free)"
   foreach($sub in 'steamapps\libraryfolders.vdf','config\libraryfolders.vdf'){
    $vdf=Join-Path $root $sub
    try{if(Test-Path -LiteralPath $vdf){
     foreach($line in Get-Content -LiteralPath $vdf -Encoding UTF8){
      if($line -match '^\s*"(?:path|\d+)"\s+"([A-Za-z]:[\\/][^"]*)"'){Agregar ($Matches[1].Replace('\\','\'))}
     }
    }}catch{Fallo $_ $vdf}
   }
   foreach($sub in 'steamapps','config\lua','config\stplug-in','config\depotcache','depotcache'){
    $dir=Join-Path $root $sub
    try{
     if(!(Test-Path -LiteralPath $dir)){Registrar 'Ausente' $dir 'Carpeta opcional';continue}
     $info=Get-Item -LiteralPath $dir -Force
     if($info.Attributes -band [IO.FileAttributes]::ReparsePoint){$stats.Omitidos++;Registrar 'Omitido' $dir 'Enlace';continue}
     foreach($file in Get-ChildItem -LiteralPath $dir -File -Force){
      if($file.Name -notmatch '^(appmanifest_\d+\.acf|.+\.(lua|manifest))$'){continue}
      try{
       if($file.Attributes -band [IO.FileAttributes]::ReparsePoint){$stats.Omitidos++;Registrar 'Omitido' $file.FullName 'Enlace';continue}
       $stats.Archivos++
       if(!$file.Length){Registrar 'Error' $file.FullName 'Archivo vacío' $MyInvocation.ScriptLineNumber;continue}
       $hash=(Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
       Registrar 'Leído' $file.FullName "$($file.Length) bytes | SHA256 $hash"
      }catch{Fallo $_ $file.FullName}
     }
    }catch{Fallo $_ $dir}
   }
  }catch{Fallo $_ $root}
 }
 if(!$stats.Bibliotecas){Registrar 'Error' '' 'No se encontró ninguna biblioteca accesible'}
}catch{Fallo $_ 'Diagnóstico'}
finally{
 Registrar 'Resumen' '' ($stats|ConvertTo-Json -Compress)
 $writer.Dispose()
 Write-Host "Informe guardado en esta computadora."
 Write-Host 'Esta revisión no instala juegos ni envía datos.'
}
if($stats.Errores){exit 1}
