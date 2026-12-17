<#
  Instalar-XLerate.ps1 - instala o XLerate Pessoal no Excel SEM senha de admin
  e SEM precisar adicionar o suplemento toda vez que abre o Excel.

  Como funciona:
    O Excel le, a cada inicializacao, a chave de registro do USUARIO
      HKCU\Software\Microsoft\Office\16.0\WEF\Developer
    Todo manifest listado ali e carregado automaticamente (e o mesmo mecanismo
    que o "npm start" do Office usa para sideload). Por ser HKCU, nao precisa de
    admin, nao precisa de pasta compartilhada e nao precisa de Trust Center.

    O codigo do suplemento continua vindo do GitHub Pages
    (https://leonardoleonell.github.io/XLerate/). Mudanca so de codigo chega
    sozinha; este script so precisa rodar de novo quando o manifest mudar
    (atalho novo, botao novo na ribbon) - o Publicar-Versao.ps1 ja faz a copia.

  Uso (PowerShell, Excel fechado):
    .\Instalar-XLerate.ps1                 # instala / atualiza
    .\Instalar-XLerate.ps1 -Desinstalar    # remove

  Se o PowerShell bloquear o script:
    powershell -ExecutionPolicy Bypass -File .\Instalar-XLerate.ps1
#>
param(
  [switch]$Desinstalar,
  # Manifest de origem. Padrao: o XLerate\manifest.xml deste repo.
  [string]$Manifest = (Join-Path $PSScriptRoot 'XLerate\manifest.xml')
)

$ErrorActionPreference = 'Stop'
$localDir  = Join-Path $env:LOCALAPPDATA 'XLerate Pessoal'
$destino   = Join-Path $localDir 'manifest.xml'
$devKey    = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'

function Step($msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }

if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
  throw 'Feche o Excel antes de rodar este script.'
}

if ($Desinstalar) {
  Step 'Removendo o XLerate Pessoal do registro'
  if (Test-Path $devKey) {
    $props = (Get-ItemProperty $devKey).PSObject.Properties |
      Where-Object { $_.Value -eq $destino -or $_.Name -eq $destino }
    foreach ($p in $props) { Remove-ItemProperty -Path $devKey -Name $p.Name; Write-Host "  removido: $($p.Name)" }
  }
  Write-Host "`nPronto. Abra o Excel: a aba XLerate nao deve mais aparecer." -ForegroundColor Green
  return
}

if (-not (Test-Path $Manifest)) { throw "Manifest nao encontrado: $Manifest" }
[xml]$xml = Get-Content $Manifest -Raw -Encoding UTF8
$id = $xml.OfficeApp.Id
Write-Host "Suplemento: $($xml.OfficeApp.DisplayName.DefaultValue)  versao $($xml.OfficeApp.Version)  id $id"

Step "Copiando manifest para $localDir"
New-Item -ItemType Directory -Force $localDir | Out-Null
Copy-Item $Manifest $destino -Force

Step 'Registrando no Excel (HKCU, sem admin)'
New-Item -Path $devKey -Force | Out-Null
# Remove registros antigos que apontem para outro caminho do mesmo manifest
(Get-ItemProperty $devKey).PSObject.Properties |
  Where-Object { $_.Name -notlike 'PS*' -and $_.Value -like '*XLerate*manifest*.xml' -and $_.Value -ne $destino } |
  ForEach-Object { Remove-ItemProperty -Path $devKey -Name $_.Name; Write-Host "  registro antigo removido: $($_.Value)" }
New-ItemProperty -Path $devKey -Name $destino -Value $destino -PropertyType String -Force | Out-Null
Write-Host "  $devKey"
Write-Host "  $destino"

Step 'Limpando cache do XLerate no Office (so dele)'
$wef = '\\?\' + (Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef')
if (Test-Path -LiteralPath $wef) {
  Get-ChildItem -LiteralPath $wef -Directory -Filter '{*}' -ErrorAction SilentlyContinue |
    ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -Directory -ErrorAction SilentlyContinue } |
    ForEach-Object { foreach ($sub in 'Manifests', 'ExtendedManifest') {
      $d = "$($_.FullName)\$sub"
      if (Test-Path -LiteralPath $d) {
        Get-ChildItem -LiteralPath $d -Force | Where-Object Name -like "$id*" |
          ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction SilentlyContinue; Write-Host "  apagado: $($_.Name)" }
      } } }
}

Write-Host "`nPronto. Abra o Excel: a aba XLerate deve aparecer sozinha," -ForegroundColor Green
Write-Host 'hoje e em toda abertura seguinte. Se nao aparecer, veja a secao' -ForegroundColor Green
Write-Host '"Instalacao sem admin" no Readme.' -ForegroundColor Green
