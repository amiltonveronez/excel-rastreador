@echo off
rem Rastreador de Formulas - instalar, atualizar ou desinstalar (somente no seu usuario do Windows).
rem Este arquivo e texto puro: abra no Bloco de Notas para ler tudo antes de executar.
rem Nao instala programas. Mexe somente em:
rem   - a pasta %LOCALAPPDATA%\RastreadorFormulas (onde fica o manifest, arquivo que diz ao Excel onde esta o Rastreador)
rem   - o compartilhamento \\NOME-DO-COMPUTADOR\RastreadorFormulas dessa pasta, com leitura so para o seu usuario
rem     (o Excel so aceita catalogos em pasta compartilhada; criar ou remover pede administrador uma vez)
rem   - o registro HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs (lista de catalogos confiaveis do Excel)
rem   - o registro HKCU\Software\Microsoft\Office\16.0\WEF\Developer, so a entrada do Rastreador deixada pelo instalador 1.0
rem   - se voce aceitar, o cadastro antigo de outra pasta compartilhada do Rastreador
rem Nao mexe no cache do Office nem no cadastro de suplementos de terceiros.
setlocal
set "RASTREADOR_CANAL=mais recente"
set "RASTREADOR_MANIFEST=https://amiltonveronez.github.io/excel-rastreador/manifest.xml"
set "RASTREADOR_SELF=%~f0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -Command "$t=[IO.File]::ReadAllText($env:RASTREADOR_SELF,[Text.Encoding]::UTF8); $i=$t.LastIndexOf('#>>PS'); & ([ScriptBlock]::Create($t.Substring($i)))"
echo.
pause
exit /b
#>>PS
# ---- Parte em PowerShell (o .cmd acima so chama este trecho) ----
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$VersaoInstalador = '1.2.1'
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
$PoliticaKey   = 'HKCU:\Software\Policies\Microsoft\Office\16.0\WEF'
$SharesKey     = 'HKLM:\SYSTEM\CurrentControlSet\Services\LanmanServer\Shares'
$Feito         = New-Object System.Collections.ArrayList   # o que ja mudou, para a mensagem de erro dizer a verdade
$DevKey        = $OfficeKey + '\WEF\Developer'

function Pergunta([string]$texto) {
  do { $r = ([string](Read-Host ($texto + ' (S/N)'))).Trim().ToUpper() } until ($r -eq 'S' -or $r -eq 'N')
  return ($r -eq 'S')
}

function ExcelFechado {
  $sessao = (Get-Process -Id $PID).SessionId
  while (Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $sessao }) {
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
    $p = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -Verb RunAs -Wait -PassThru -WindowStyle Hidden -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $b64)
  } catch {
    throw 'a permissão de administrador foi recusada.'
  }
  if ($p.ExitCode -ne 0) { throw 'o Windows não conseguiu concluir a etapa de administrador.' }
}

function Aspas([string]$s) { return "'" + $s.Replace("'", "''") + "'" }

function EstadoCompartilhamento {
  # 'ausente', 'nosso' (aponta para a nossa pasta) ou 'outro'. Le do Windows, sem administrador e sem depender da rede
  $v = $null
  try { $v = (Get-ItemProperty -Path $SharesKey -Name $Compartilhamento -ErrorAction Stop).$Compartilhamento } catch { }
  if (-not $v) { return 'ausente' }
  foreach ($linha in $v) {
    if ($linha -like 'Path=*') {
      if ($linha.Substring(5).TrimEnd('\') -eq $Pasta) { return 'nosso' }
      return 'outro'
    }
  }
  return 'outro'
}

function ManifestVisivel([string]$esperado) {
  # O Excel le pela rede: confere se o que ele vai ler e mesmo o arquivo esperado
  $f = $Unc + '\manifest.xml'
  try { return ((Get-FileHash -LiteralPath $f -ErrorAction Stop).Hash -eq (Get-FileHash -LiteralPath $esperado -ErrorAction Stop).Hash) } catch { return $false }
}

function CriarCompartilhamento {
  if ((EstadoCompartilhamento) -ne 'nosso') {
    $conta = $env:USERDOMAIN + '\' + $env:USERNAME
    $cmd = 'New-SmbShare -Name ' + (Aspas $Compartilhamento) + ' -Path ' + (Aspas $Pasta) + ' -ReadAccess ' + (Aspas $conta) + " -Description 'Rastreador de Formulas (somente o manifest)' | Out-Null"
    ComoAdministrador $cmd ('Vou compartilhar a pasta ' + $Pasta + ' como ' + $Unc + ', com leitura só para ' + $conta + '.')
    [void]$Feito.Add('pasta compartilhada como ' + $Unc)
    Start-Sleep -Seconds 1
  }
  if (-not (ManifestVisivel $ManifestLocal)) { throw ('o compartilhamento ' + $Unc + ' existe, mas não consegui ler o manifest por ele.') }
  Write-Host ('Pasta compartilhada: ' + $Unc) -ForegroundColor Green
}

function RemoverCompartilhamento {
  $estado = EstadoCompartilhamento
  if ($estado -eq 'outro') { Write-Host ('O compartilhamento ' + $Unc + ' aponta para outra pasta. Não é deste instalador e fica como está.') -ForegroundColor Yellow }
  if ($estado -ne 'nosso') { return }
  ComoAdministrador ('Remove-SmbShare -Name ' + (Aspas $Compartilhamento) + ' -Force') ('Vou remover o compartilhamento ' + $Unc + '.')
  [void]$Feito.Add('compartilhamento removido')
}

function Catalogos {
  # Todos os catalogos confiaveis do Excel, menos o nosso
  if (-not (Test-Path $CatKey)) { return @() }
  $lista = @()
  foreach ($k in Get-ChildItem -Path $CatKey) {
    if ($k.PSChildName -eq ('{' + $CatalogoId + '}')) { continue }
    $p = Get-ItemProperty -Path $k.PSPath -ErrorAction SilentlyContinue
    if ($p -and $p.Url) {
      $lista += [pscustomobject]@{
        Chave = $k.PSPath; Url = [string]$p.Url
        Antigo = ([string]$p.Url -match 'Rastreador')
        NoMenu = (([string]$p.Url).StartsWith('\\') -and $p.Flags -eq 1)
      }
    }
  }
  return $lista
}

function CatalogosAntigos { return @(Catalogos | Where-Object { $_.Antigo }) }

function ConfirmarCatalogosAntigos {
  # So pergunta; quem remove e RemoverCatalogos, depois
  $cats = @(CatalogosAntigos)
  if ($cats.Count -eq 0) { return @() }
  Write-Host ''
  Write-Host 'Encontrei o cadastro de outra pasta compartilhada com "Rastreador" no nome:'
  foreach ($c in $cats) { Write-Host ('   ' + $c.Url) }
  Write-Host 'Se for uma instalação antiga do Rastreador de Fórmulas, remova. Se for de outro programa, responda N.'
  if (Pergunta 'Remover esse cadastro do Excel? A pasta e os arquivos dela não são apagados') { return $cats }
  Write-Host 'Cadastro mantido.'
  return @()
}

function RemoverCatalogos($cats) {
  foreach ($c in @($cats)) {
    if ($c) { Remove-Item -LiteralPath $c.Chave -Recurse -Force; [void]$Feito.Add('cadastro antigo removido: ' + $c.Url); Write-Host ('Cadastro antigo removido: ' + $c.Url) -ForegroundColor Green }
  }
}

function RegistroDesenvolvedor {
  return (((Test-Path $DevKey) -and (Get-ItemProperty -Path $DevKey -Name $AddinId -ErrorAction SilentlyContinue)) -or (Test-Path ($DevKey + '\' + $AddinId)))
}

function RemoverRegistroDesenvolvedor {
  # Instalador 1.0 registrava o Rastreador como suplemento de desenvolvedor; o Excel não mantinha botão nem atalhos.
  $achou = $false
  if ((Test-Path $DevKey) -and (Get-ItemProperty -Path $DevKey -Name $AddinId -ErrorAction SilentlyContinue)) {
    Remove-ItemProperty -Path $DevKey -Name $AddinId -Force; $achou = $true
  }
  if (Test-Path ($DevKey + '\' + $AddinId)) { Remove-Item -Path ($DevKey + '\' + $AddinId) -Recurse -Force; $achou = $true }
  if ($achou) { [void]$Feito.Add('registro do instalador 1.0 removido'); Write-Host 'Removido o registro de "suplemento de desenvolvedor" da versão anterior do instalador.' }
}

function CatalogoOk {
  if (-not (Test-Path $NossoCat)) { return $false }
  $p = Get-ItemProperty -Path $NossoCat
  return ($p.Url -eq $Unc -and $p.Flags -eq 1)
}

function DicaAtalhos {
  Write-Host ''
  Write-Host 'Atalhos: se o Excel perguntar o que Ctrl+Q e Ctrl+Shift+Q devem fazer, escolha o Rastreador.'
  Write-Host 'Se um atalho mostrar "This add-in could not be started", digite na caixa de pesquisa do Excel:'
  Write-Host '   Reset Office Add-in Shortcut Preferences'
  Write-Host 'Isso apaga as escolhas de atalho de todos os suplementos web; o Excel volta a perguntar quando houver conflito.'
}

function PassoAdd {
  Write-Host '   Excel em inglês:   Home > Add-ins > More Add-ins > SHARED FOLDER > Rastreador de Fórmulas > Add'
  Write-Host '   Excel em português: Página Inicial > Suplementos > Mais Suplementos > PASTA COMPARTILHADA > Rastreador de Fórmulas > Adicionar'
}

function Instalar {
  if (-not (Test-Path $OfficeKey)) {
    Write-Host 'Não encontrei o Microsoft 365 (Office 16) neste usuário do Windows. Nada foi alterado.' -ForegroundColor Red
    return
  }
  if (-not (ExcelFechado)) { Write-Host 'Cancelado. Nada foi alterado.'; return }

  if ((Test-Path $PoliticaKey) -and @(Get-ChildItem -Path $PoliticaKey -Recurse -ErrorAction SilentlyContinue).Count + (Get-Item -Path $PoliticaKey).ValueCount -gt 0) {
    Write-Host 'Este Excel tem regras de suplementos definidas pela empresa. Fale com a área de tecnologia. Nada foi alterado.' -ForegroundColor Yellow
    return
  }
  if ((EstadoCompartilhamento) -eq 'outro') {
    Write-Host ('Já existe um compartilhamento ' + $Unc + ' apontando para outra pasta (talvez de outro usuário deste computador). Nada foi alterado.') -ForegroundColor Yellow
    return
  }

  # 1) Perguntas e conferencias: nada e alterado ate o fim desta parte
  $remover = @(ConfirmarCatalogosAntigos)
  $outros = @(Catalogos | Where-Object { $_.NoMenu -and ($remover.Chave -notcontains $_.Chave) })
  if ($outros.Count -gt 0) {
    Write-Host ''
    Write-Host 'Parei para não prejudicar outro suplemento. O Excel mostra uma pasta compartilhada por vez, e esta já está em uso:' -ForegroundColor Yellow
    foreach ($c in $outros) { Write-Host ('   ' + $c.Url) }
    Write-Host 'Nada foi alterado. Fale com quem enviou o Rastreador antes de continuar.'
    return
  }
  Write-Host ''
  Write-Host ('Baixando o manifest: ' + $ManifestUrl)
  try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
  $tmp = [IO.Path]::GetTempFileName()
  try {
    Invoke-WebRequest -Uri $ManifestUrl -OutFile $tmp -UseBasicParsing
    $xml = $null
    try { $xml = [xml](Get-Content -LiteralPath $tmp -Raw -Encoding UTF8) } catch { }
    if (-not $xml -or $xml.OfficeApp.Id -ne $AddinId) { throw 'o arquivo baixado não é o manifest do Rastreador.' }
    $nova = [string]$xml.OfficeApp.Version
    $estava = Instalado
    $antes = VersaoInstalada
    $igual = (Test-Path -LiteralPath $ManifestLocal) -and ((Get-FileHash -LiteralPath $tmp).Hash -eq (Get-FileHash -LiteralPath $ManifestLocal).Hash)
    if ($igual -and $remover.Count -eq 0 -and (CatalogoOk) -and -not (RegistroDesenvolvedor) -and ((EstadoCompartilhamento) -eq 'nosso') -and (ManifestVisivel $tmp)) {
      Write-Host ''
      Write-Host ("O Rastreador já está atualizado (manifest $nova, canal $Canal). Nada foi alterado.") -ForegroundColor Green
      Write-Host 'O painel se atualiza sozinho quando você abre o Excel. Se o botão não aparecer, adicione de novo:'
      PassoAdd
      DicaAtalhos
      return
    }

    # 2) Alteracoes. O cadastro no Excel fica por ultimo: se algo falhar antes, o Excel nao aponta para uma pasta incompleta
    New-Item -ItemType Directory -Path $Pasta -Force | Out-Null
    Copy-Item -LiteralPath $tmp -Destination $ManifestLocal -Force
    Set-Content -LiteralPath $CanalLocal -Value $Canal -Encoding UTF8
    [void]$Feito.Add('arquivos gravados em ' + $Pasta)
  } finally {
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
  }
  CriarCompartilhamento
  RemoverRegistroDesenvolvedor
  RemoverCatalogos $remover
  if (-not (Test-Path $NossoCat)) { New-Item -Path $NossoCat -Force | Out-Null }
  New-ItemProperty -Path $NossoCat -Name 'Id' -Value ('{' + $CatalogoId + '}') -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $NossoCat -Name 'Url' -Value $Unc -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $NossoCat -Name 'Flags' -Value 1 -PropertyType DWord -Force | Out-Null
  [void]$Feito.Add('cadastro no Excel')
  Write-Host ''
  if ($estava) {
    Write-Host ("Rastreador atualizado (manifest $antes -> $nova, canal $Canal).") -ForegroundColor Green
    Write-Host 'Abra o Excel. Se o botão Rastrear Fórmulas não aparecer ou não mudar, adicione de novo:'
  } else {
    Write-Host ("Rastreador instalado (manifest $nova, canal $Canal).") -ForegroundColor Green
    Write-Host 'Falta um passo, só desta vez. No Excel:'
  }
  PassoAdd
  Write-Host 'O botão Rastrear Fórmulas fica na guia Página Inicial (Home).'
  DicaAtalhos
}

function Desinstalar {
  if (-not (ExcelFechado)) { Write-Host 'Cancelado. Nada foi alterado.'; return }
  $remover = @(ConfirmarCatalogosAntigos)
  # Administrador primeiro: se for recusado, nada muda
  RemoverCompartilhamento
  if (Test-Path $NossoCat) { Remove-Item -Path $NossoCat -Recurse -Force; [void]$Feito.Add('cadastro no Excel removido') }
  RemoverCatalogos $remover
  RemoverRegistroDesenvolvedor
  # So os nossos arquivos; a pasta sai se ficar vazia
  $nossos = @($ManifestLocal, $CanalLocal | Where-Object { Test-Path -LiteralPath $_ })
  if ($nossos.Count -gt 0) { Remove-Item -LiteralPath $nossos -Force; [void]$Feito.Add('arquivos do Rastreador removidos') }
  if ((Test-Path -LiteralPath $Pasta) -and @(Get-ChildItem -LiteralPath $Pasta -Force).Count -eq 0) { Remove-Item -LiteralPath $Pasta -Force }
  Write-Host ''
  if ($Feito.Count -gt 0) { Write-Host ('Pronto: ' + ($Feito -join '; ') + '.') -ForegroundColor Green }
  else { Write-Host 'Este instalador não tinha instalado nada neste usuário.' }
  Write-Host 'Se Ctrl+Q ou Ctrl+Shift+Q ainda mostrarem um erro do Rastreador, digite na caixa de pesquisa do Excel:'
  Write-Host '   Reset Office Add-in Shortcut Preferences'
  Write-Host 'Depois aperte cada atalho. O Excel ainda pode citar o Rastreador: escolha a primeira opção, que é a do próprio Excel.'
}

try {
  Write-Host ''
  Write-Host ('=== Rastreador de Fórmulas: instalador ' + $VersaoInstalador + ' ===') -ForegroundColor Cyan
  Write-Host ('Este instalador usa o canal: ' + $Canal)
  if (Instalado) { Write-Host ('Situação: instalado (manifest ' + (VersaoInstalada) + ', canal ' + (CanalInstalado) + ').') }
  else { Write-Host 'Situação: não instalado por este instalador.' }
  if (@(CatalogosAntigos).Count -gt 0) { Write-Host 'Também existe o cadastro de outra pasta compartilhada com "Rastreador" no nome.' }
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
  if ($Feito.Count -eq 0) { Write-Host 'Nada foi alterado.' }
  else { Write-Host ('Já tinha sido feito: ' + ($Feito -join '; ') + '. O resto ficou como estava.') }
  Write-Host 'Você pode rodar o instalador de novo.'
}
