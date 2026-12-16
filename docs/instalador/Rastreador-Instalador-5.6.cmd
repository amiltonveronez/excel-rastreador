@echo off
rem Rastreador de Formulas - instalar, atualizar ou desinstalar (somente no seu usuario do Windows).
rem Este arquivo e texto puro: abra no Bloco de Notas para ler tudo antes de executar.
rem Nao instala programas. Mexe somente em:
rem   - a pasta %LOCALAPPDATA%\RastreadorFormulas (onde fica o manifest, arquivo que diz ao Excel onde esta o Rastreador)
rem   - o compartilhamento \\NOME-DO-COMPUTADOR\RastreadorFormulas dessa pasta, com leitura so para o seu usuario
rem     (o Excel so aceita catalogos em pasta compartilhada; criar ou remover pede administrador uma vez)
rem   - o registro HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs (lista de catalogos confiaveis do Excel)
rem   - o cache de suplementos do Office (%LOCALAPPDATA%\Microsoft\Office\16.0\Wef)
rem   - se voce aceitar, o cadastro antigo de outra pasta compartilhada do Rastreador
setlocal
set "RASTREADOR_CANAL=piloto 5.6"
set "RASTREADOR_MANIFEST=https://amiltonveronez.github.io/excel-rastreador/v5.6/manifest.xml"
set "RASTREADOR_SELF=%~f0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$t=[IO.File]::ReadAllText($env:RASTREADOR_SELF,[Text.Encoding]::UTF8); $i=$t.LastIndexOf('#>>PS'); & ([ScriptBlock]::Create($t.Substring($i)))"
echo.
pause
exit /b
#>>PS
# ---- Parte em PowerShell (o .cmd acima so chama este trecho) ----
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$AddinId       = 'b9a4835a-d143-4409-9576-dd11c31db28d'
$CatalogoId    = 'cd74bc71-71a8-4028-a579-4deac394b12d'
$Canal         = $env:RASTREADOR_CANAL
$ManifestUrl   = $env:RASTREADOR_MANIFEST
$Pasta         = Join-Path $env:LOCALAPPDATA 'RastreadorFormulas'
$ManifestLocal = Join-Path $Pasta 'manifest.xml'
$CanalLocal    = Join-Path $Pasta 'canal.txt'
$Compartilhamento = 'RastreadorFormulas'
$Unc           = '\\' + $env:COMPUTERNAME + '\' + $Compartilhamento
$OfficeKey     = 'HKCU:\Software\Microsoft\Office\16.0'
$CatKey        = $OfficeKey + '\WEF\TrustedCatalogs'
$NossoCat      = $CatKey + '\{' + $CatalogoId + '}'
$DevKey        = $OfficeKey + '\WEF\Developer'
$Cache         = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'

function Pergunta([string]$texto) {
  do { $r = ([string](Read-Host ($texto + ' (S/N)'))).Trim().ToUpper() } until ($r -eq 'S' -or $r -eq 'N')
  return ($r -eq 'S')
}

function ExcelFechado {
  while (Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue) {
    Write-Host ''
    Write-Host 'O Excel está aberto. Salve seu trabalho, feche todas as janelas do Excel e tecle Enter.' -ForegroundColor Yellow
    $r = [string](Read-Host 'Para cancelar, digite C e tecle Enter')
    if ($r.Trim().ToUpper() -eq 'C') { return $false }
  }
  return $true
}

function Instalado { return (Test-Path $NossoCat) }

function VersaoInstalada {
  if (-not (Test-Path -LiteralPath $ManifestLocal)) { return $null }
  try { return ([xml](Get-Content -LiteralPath $ManifestLocal -Raw -Encoding UTF8)).OfficeApp.Version } catch { return '?' }
}

function CanalInstalado {
  if (-not (Test-Path -LiteralPath $CanalLocal)) { return '?' }
  return ([string](Get-Content -LiteralPath $CanalLocal -Raw -Encoding UTF8)).Trim()
}

function ComoAdministrador([string]$comando, [string]$motivo) {
  Write-Host ''
  Write-Host $motivo
  Write-Host 'O Windows vai pedir permissão de administrador. Clique em Sim.' -ForegroundColor Yellow
  $codigo = '$ErrorActionPreference=''Stop''; try { ' + $comando + '; exit 0 } catch { exit 1 }'
  $b64 = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($codigo))
  try {
    $p = Start-Process -FilePath 'powershell.exe' -Verb RunAs -Wait -PassThru -WindowStyle Hidden -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $b64)
  } catch {
    throw 'a permissão de administrador foi recusada.'
  }
  if ($p.ExitCode -ne 0) { throw 'o Windows não conseguiu concluir a etapa de administrador.' }
}

function CompartilhamentoOk { return (Test-Path -LiteralPath (Join-Path $Unc 'manifest.xml')) }

function CriarCompartilhamento {
  if (CompartilhamentoOk) { return }
  $conta = $env:USERDOMAIN + '\' + $env:USERNAME
  $cmd = "New-SmbShare -Name '$Compartilhamento' -Path '" + $Pasta.Replace("'", "''") + "' -ReadAccess '" + $conta.Replace("'", "''") + "' -Description 'Rastreador de Formulas (somente o manifest)' | Out-Null"
  ComoAdministrador $cmd ('Vou compartilhar a pasta ' + $Pasta + ' como ' + $Unc + ', com leitura só para ' + $conta + '.')
  Start-Sleep -Seconds 1
  if (-not (CompartilhamentoOk)) { throw ('o compartilhamento ' + $Unc + ' foi criado, mas não está acessível.') }
  Write-Host ('Pasta compartilhada: ' + $Unc) -ForegroundColor Green
}

function RemoverCompartilhamento {
  if (-not (Test-Path -LiteralPath $Unc)) { return $false }
  ComoAdministrador ("Remove-SmbShare -Name '$Compartilhamento' -Force") ('Vou remover o compartilhamento ' + $Unc + '.')
  return $true
}

function CatalogosAntigos {
  if (-not (Test-Path $CatKey)) { return @() }
  $lista = @()
  foreach ($k in Get-ChildItem -Path $CatKey) {
    if ($k.PSChildName -eq ('{' + $CatalogoId + '}')) { continue }
    $p = Get-ItemProperty -Path $k.PSPath -ErrorAction SilentlyContinue
    if ($p -and $p.Url -and ([string]$p.Url) -match 'Rastreador') {
      $lista += [pscustomobject]@{ Chave = $k.PSPath; Url = [string]$p.Url }
    }
  }
  return $lista
}

function RemoverCatalogosAntigos {
  $cats = @(CatalogosAntigos)
  if ($cats.Count -eq 0) { return }
  Write-Host ''
  Write-Host 'Encontrei o cadastro de outra pasta compartilhada do Rastreador (instalação antiga):'
  foreach ($c in $cats) { Write-Host ('   ' + $c.Url) }
  Write-Host 'Se ele ficar, o Excel pode mostrar dois Rastreadores.'
  if (Pergunta 'Remover esse cadastro do Excel? A pasta e os arquivos dela não são apagados') {
    foreach ($c in $cats) { Remove-Item -LiteralPath $c.Chave -Recurse -Force }
    Write-Host 'Cadastro antigo removido.' -ForegroundColor Green
  } else {
    Write-Host 'Cadastro antigo mantido.'
  }
}

function RemoverRegistroDesenvolvedor {
  # Instalador 1.0 registrava o Rastreador como suplemento de desenvolvedor; o Excel não mantinha botão nem atalhos.
  $achou = $false
  if ((Test-Path $DevKey) -and (Get-ItemProperty -Path $DevKey -Name $AddinId -ErrorAction SilentlyContinue)) {
    Remove-ItemProperty -Path $DevKey -Name $AddinId -Force; $achou = $true
  }
  if (Test-Path ($DevKey + '\' + $AddinId)) { Remove-Item -Path ($DevKey + '\' + $AddinId) -Recurse -Force; $achou = $true }
  if ($achou) { Write-Host 'Removido o registro de "suplemento de desenvolvedor" da versão anterior do instalador.' }
}

function LimparCache {
  if (-not (Test-Path -LiteralPath $Cache)) { return }
  $falhas = 0
  foreach ($item in Get-ChildItem -LiteralPath $Cache -Force) {
    try { Remove-Item -LiteralPath $item.FullName -Recurse -Force } catch { $falhas++ }
  }
  if ($falhas -gt 0) { Write-Host "Aviso: $falhas item(ns) do cache do Office estavam em uso e ficaram. Reinicie o computador se o Excel mostrar a versão antiga." -ForegroundColor Yellow }
  else { Write-Host 'Cache de suplementos do Office limpo (o Excel baixa de novo o que precisar).' }
}

function Instalar {
  if (-not (Test-Path $OfficeKey)) {
    Write-Host 'Não encontrei o Microsoft 365 (Office 16) neste usuário do Windows. Nada foi alterado.' -ForegroundColor Red
    return
  }
  if (-not (ExcelFechado)) { Write-Host 'Cancelado. Nada foi alterado.'; return }
  Write-Host ''
  Write-Host ('Baixando o manifest: ' + $ManifestUrl)
  try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
  $tmp = [IO.Path]::GetTempFileName()
  try {
    Invoke-WebRequest -Uri $ManifestUrl -OutFile $tmp -UseBasicParsing
    $xml = $null
    try { $xml = [xml](Get-Content -LiteralPath $tmp -Raw -Encoding UTF8) } catch { }
    if (-not $xml -or $xml.OfficeApp.Id -ne $AddinId) { throw 'o arquivo baixado não é o manifest do Rastreador. Nada foi alterado.' }
    $nova = [string]$xml.OfficeApp.Version
    $antes = $null
    if (Instalado) { $antes = VersaoInstalada }
    New-Item -ItemType Directory -Path $Pasta -Force | Out-Null
    Copy-Item -LiteralPath $tmp -Destination $ManifestLocal -Force
    Set-Content -LiteralPath $CanalLocal -Value $Canal -Encoding UTF8
  } finally {
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
  }
  CriarCompartilhamento
  RemoverRegistroDesenvolvedor
  RemoverCatalogosAntigos
  if (-not (Test-Path $NossoCat)) { New-Item -Path $NossoCat -Force | Out-Null }
  New-ItemProperty -Path $NossoCat -Name 'Id' -Value ('{' + $CatalogoId + '}') -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $NossoCat -Name 'Url' -Value $Unc -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $NossoCat -Name 'Flags' -Value 1 -PropertyType DWord -Force | Out-Null
  LimparCache
  Write-Host ''
  if ($antes) {
    Write-Host ("Rastreador atualizado (manifest $antes -> $nova, canal $Canal).") -ForegroundColor Green
    Write-Host 'Abra o Excel e use normalmente.'
  } else {
    Write-Host ("Rastreador instalado (manifest $nova, canal $Canal).") -ForegroundColor Green
    Write-Host 'Falta um passo, só desta vez. No Excel:'
    Write-Host '   Excel em inglês:   Home > Add-ins > More Add-ins > SHARED FOLDER > Rastreador de Fórmulas > Add'
    Write-Host '   Excel em português: Página Inicial > Suplementos > Mais Suplementos > PASTA COMPARTILHADA > Rastreador de Fórmulas > Adicionar'
    Write-Host 'Depois disso, o botão Rastrear Fórmulas fica na guia Página Inicial (Home).'
    Write-Host 'Se o Excel perguntar sobre os atalhos Ctrl+Q e Ctrl+Shift+Q, escolha o Rastreador.'
  }
}

function Desinstalar {
  if (-not (ExcelFechado)) { Write-Host 'Cancelado. Nada foi alterado.'; return }
  $feito = @()
  if (Test-Path $NossoCat) { Remove-Item -Path $NossoCat -Recurse -Force; $feito += 'cadastro no Excel' }
  RemoverRegistroDesenvolvedor
  if (RemoverCompartilhamento) { $feito += 'pasta compartilhada' }
  if (Test-Path -LiteralPath $Pasta) { Remove-Item -LiteralPath $Pasta -Recurse -Force; $feito += 'pasta RastreadorFormulas' }
  RemoverCatalogosAntigos
  LimparCache
  Write-Host ''
  if ($feito.Count -gt 0) { Write-Host ('Removido: ' + ($feito -join ', ') + '.') -ForegroundColor Green }
  else { Write-Host 'Este instalador não tinha instalado nada neste usuário.' }
  Write-Host 'Ao abrir o Excel, o Rastreador não aparece mais.'
}

try {
  Write-Host ''
  Write-Host '=== Rastreador de Fórmulas ===' -ForegroundColor Cyan
  Write-Host ('Este instalador usa o canal: ' + $Canal)
  if (Instalado) { Write-Host ('Situação: instalado (manifest ' + (VersaoInstalada) + ', canal ' + (CanalInstalado) + ').') }
  else { Write-Host 'Situação: não instalado por este instalador.' }
  if (@(CatalogosAntigos).Count -gt 0) { Write-Host 'Também existe o cadastro de outra pasta compartilhada do Rastreador.' }
  Write-Host ''
  Write-Host '  1 - Instalar ou atualizar'
  Write-Host '  2 - Desinstalar'
  Write-Host '  3 - Sair sem mudar nada'
  do { $op = ([string](Read-Host 'Escolha 1, 2 ou 3')).Trim() } until ($op -in @('1', '2', '3'))
  if ($op -eq '1') { Instalar }
  elseif ($op -eq '2') { Desinstalar }
  else { Write-Host 'Nada foi alterado.' }
} catch {
  Write-Host ''
  Write-Host ('Algo deu errado: ' + $_.Exception.Message) -ForegroundColor Red
  Write-Host 'O que já tinha sido feito aparece nas linhas acima. Você pode rodar o instalador de novo.'
}
