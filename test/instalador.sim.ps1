# Runs docs/instalador/*.cmd for real, with a fake registry, share, UAC and network. Nothing outside a temp folder is touched.
# Usage: pwsh -NoProfile test/instalador.sim.ps1     (PowerShell 7 on any system; Windows ships 5.1, so a real PC test is still needed)
param([string]$Cmd = (Join-Path $PSScriptRoot '../docs/instalador/Rastreador-Instalador.cmd'))
$ErrorActionPreference = 'Stop'
$M = 'Microsoft.PowerShell.Management'
$texto = [IO.File]::ReadAllText($Cmd)
$codigo = [ScriptBlock]::Create($texto.Substring($texto.LastIndexOf('#>>PS')))
$manifest = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '../docs/manifest.xml'))
$Wef = 'HKCU:\Software\Microsoft\Office\16.0\WEF'
$Cat = "$Wef\TrustedCatalogs"
$Nosso = "$Cat\{cd74bc71-71a8-4028-a579-4deac394b12d}"
$Pol = 'HKCU:\Software\Policies\Microsoft\Office\16.0\WEF'
$Shares = 'HKLM:\SYSTEM\CurrentControlSet\Services\LanmanServer\Shares'
$Id = 'b9a4835a-d143-4409-9576-dd11c31db28d'

# ---- fakes ----
function EhReg($p) { return ([string]$p -match '^HK(CU|LM):') }
function Test-Path { [CmdletBinding()] param([Parameter(Position=0)][string]$Path, [string]$LiteralPath)
  $p = if ($LiteralPath) { $LiteralPath } else { $Path }
  if (EhReg $p) { return $global:R.ContainsKey($p) }
  return (& "$M\Test-Path" -LiteralPath $p) }
function Get-ItemProperty { [CmdletBinding()] param([string]$Path, [string]$Name)
  if (-not $global:R.ContainsKey($Path)) { Write-Error "sem chave $Path"; return }
  $h = $global:R[$Path]
  if ($Name -and -not $h.Contains($Name)) { Write-Error "sem valor $Name"; return }
  return [pscustomobject]$h }
function Get-Item { [CmdletBinding()] param([string]$Path) return [pscustomobject]@{ ValueCount = $global:R[$Path].Count } }
function Get-ChildItem { [CmdletBinding()] param([string]$Path, [string]$LiteralPath, [switch]$Recurse, [switch]$Force)
  if ($LiteralPath) { return (& "$M\Get-ChildItem" -LiteralPath $LiteralPath -Force) }
  foreach ($k in @($global:R.Keys)) { if ($k.StartsWith($Path + '\') -and ($Recurse -or $k.Substring($Path.Length + 1) -notmatch '\\')) { [pscustomobject]@{ PSChildName = $k.Substring($k.LastIndexOf('\') + 1); PSPath = $k } } } }
function Remove-Item { [CmdletBinding()] param([string]$Path, [string[]]$LiteralPath, [switch]$Recurse, [switch]$Force)
  foreach ($p in @($LiteralPath) + @($Path)) { if (-not $p) { continue }
    if (EhReg $p) { foreach ($k in @($global:R.Keys)) { if ($k -eq $p -or $k.StartsWith($p + '\')) { $global:R.Remove($k) } } }
    else { & "$M\Remove-Item" -LiteralPath $p -Recurse:$Recurse -Force -ErrorAction $ErrorActionPreference } } }
function Remove-ItemProperty { [CmdletBinding()] param([string]$Path, [string]$Name, [switch]$Force) $global:R[$Path].Remove($Name) }
function New-Item { [CmdletBinding()] param([string]$ItemType, [string]$Path, [switch]$Force)
  if (EhReg $Path) { $global:R[$Path] = [ordered]@{} } else { & "$M\New-Item" -ItemType $ItemType -Path $Path -Force } }
function New-ItemProperty { [CmdletBinding()] param([string]$Path, [string]$Name, $Value, [string]$PropertyType, [switch]$Force) $global:R[$Path][$Name] = $Value }
function Get-Process { [CmdletBinding()] param([string]$Name, [int]$Id)
  if ($Name) { if ($global:Excel.Count) { $s = $global:Excel[0]; $global:Excel.RemoveAt(0); return [pscustomobject]@{ SessionId = $s } }; return }
  return [pscustomobject]@{ SessionId = 1 } }
function Get-FileHash { [CmdletBinding()] param([string]$LiteralPath)
  $p = $LiteralPath
  if ($p.StartsWith('\\PC')) { $s = $global:R[$Shares]['RastreadorFormulas']; if (-not $s) { throw 'rede' }
    $p = Join-Path (@($s | Where-Object { $_ -like 'Path=*' })[0].Substring(5)) 'manifest.xml' }
  return (Microsoft.PowerShell.Utility\Get-FileHash -LiteralPath $p) }
function Invoke-WebRequest { [CmdletBinding()] param([string]$Uri, [string]$OutFile, [switch]$UseBasicParsing)
  if ($global:Rede -eq 'fora') { throw 'sem internet' }
  [IO.File]::WriteAllText($OutFile, $global:Rede) }
function New-SmbShare { [CmdletBinding()] param($Name, $Path, $ReadAccess, $Description)
  if ($global:R[$Shares].Contains($Name)) { throw 'nome existe' }
  $global:Acesso = $ReadAccess; $global:R[$Shares][$Name] = @("ShareName=$Name", "Path=$Path", 'Type=0') }
function Remove-SmbShare { [CmdletBinding()] param($Name, [switch]$Force) $global:R[$Shares].Remove($Name) }
function Start-Process { [CmdletBinding()] param([string]$FilePath, [string]$Verb, [switch]$Wait, [switch]$PassThru, [string]$WindowStyle, [string[]]$ArgumentList)
  $global:Uac++
  if ($global:RecusaUac) { throw 'recusado' }
  $c = [Text.Encoding]::Unicode.GetString([Convert]::FromBase64String($ArgumentList[-1])) -replace 'exit (\d)', 'return $1'
  return [pscustomobject]@{ ExitCode = [int](& ([ScriptBlock]::Create($c))) } }
function Start-Sleep { }
function Read-Host { param([Parameter(Position=0)]$Prompt) if (-not $global:Resp.Count) { throw "pergunta inesperada: $Prompt" }; $r = $global:Resp[0]; $global:Resp.RemoveAt(0); return $r }
function Write-Host { param([Parameter(Position=0)]$Object, $ForegroundColor) [void]$global:Saida.Add([string]$Object) }

# ---- helpers ----
function Novo([string]$usuario = 'ana') {
  if ($global:Tmp) { & "$M\Remove-Item" -LiteralPath $global:Tmp -Recurse -Force }
  $global:Tmp = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid()); [void][IO.Directory]::CreateDirectory((Join-Path $global:Tmp $usuario))
  $env:LOCALAPPDATA = Join-Path $global:Tmp $usuario; $env:COMPUTERNAME = 'PC'; $env:USERDOMAIN = 'PC'; $env:USERNAME = $usuario
  $env:RASTREADOR_CANAL = 'mais recente'; $env:RASTREADOR_MANIFEST = 'https://x/manifest.xml'
  $global:Pasta = Join-Path $env:LOCALAPPDATA 'RastreadorFormulas'
  $global:CacheArq = Join-Path $env:LOCALAPPDATA 'Microsoft/Office/16.0/Wef/outro.txt'
  [void][IO.Directory]::CreateDirectory((Split-Path $global:CacheArq)); [IO.File]::WriteAllText($global:CacheArq, 'x')
  $global:R = @{ 'HKCU:\Software\Microsoft\Office\16.0' = [ordered]@{}; $Shares = [ordered]@{} }
  $global:Rede = $manifest; $global:RecusaUac = $false; $global:Excel = [Collections.ArrayList]@() }
function Catalogo($guid, $url, $flags) { if (-not $global:R.ContainsKey($Cat)) { $global:R[$Cat] = [ordered]@{} }; $global:R["$Cat\{$guid}"] = [ordered]@{ Id = "{$guid}"; Url = $url; Flags = $flags } }
function Foto { return (@($global:R.Keys | Sort-Object | ForEach-Object { $_ + '=' + ($global:R[$_] | ConvertTo-Json -Compress) }) -join "`n") + (@(& "$M\Get-ChildItem" -LiteralPath $global:Tmp -Recurse -File | ForEach-Object { $_.FullName + (Microsoft.PowerShell.Utility\Get-FileHash $_.FullName).Hash }) -join "`n") }
function Rodar { $global:Resp = [Collections.ArrayList]@($args); $global:Saida = [Collections.ArrayList]@(); $global:Uac = 0
  & $codigo
  $global:T = $global:Saida -join "`n"
  Ok ($global:Resp.Count -eq 0) 'todas as respostas usadas'
  Ok ([IO.File]::Exists($global:CacheArq)) 'cache do Office intacto' }
$global:N = 0; $global:Falhas = 0; $global:Caso = ''
function Caso($n) { $global:Caso = $n }
function Ok($c, $m) { $global:N++; if (-not $c) { $global:Falhas++; [Console]::WriteLine("FALHOU [$($global:Caso)] $m`n$($global:T)`n") } }
function Tem($s) { Ok ($global:T.Contains($s)) "mensagem: $s" }

# ---- scenarios ----
Caso 'instalacao nova'; Novo; Rodar 1
Tem 'Rastreador instalado (manifest 1.4.0.0'; Ok ($Uac -eq 1) 'um pedido de administrador'; Ok ($R[$Nosso].Flags -eq 1 -and $R[$Nosso].Url -eq '\\PC\RastreadorFormulas') 'catalogo'; Ok ($Acesso -eq 'PC\ana') 'leitura so do usuario'
Caso 'repetir sem mudanca'; $f = Foto; Rodar 1; Tem 'Nada foi alterado'; Ok ($Uac -eq 0) 'sem administrador'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'catalogo desmarcado'; $R[$Nosso].Flags = 0; Rodar 1; Tem 'Rastreador atualizado'; Ok ($R[$Nosso].Flags -eq 1) 'marcado'; Ok ($Uac -eq 0) 'sem administrador'
Caso 'manifest novo'; $global:Rede = $manifest.Replace('<Version>1.4.0.0', '<Version>1.5.0.0'); Rodar 1; Tem '1.4.0.0 -> 1.5.0.0'; Ok ($Uac -eq 0) 'sem administrador'
Caso 'resto do 1.0'; $R["$Wef\Developer"] = [ordered]@{ $Id = 'x'; outro = 'y' }; $R["$Wef\Developer\$Id"] = [ordered]@{}; Rodar 1; Ok ($R["$Wef\Developer"].Count -eq 1 -and $R["$Wef\Developer"].outro -eq 'y' -and -not $R.ContainsKey("$Wef\Developer\$Id")) 'so a nossa entrada sai'
Caso 'desinstalar, administrador recusado'; $f = Foto; $global:RecusaUac = $true; Rodar 2; Tem 'Nada foi alterado.'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'desinstalar'; $global:RecusaUac = $false; Catalogo 'aaa' '\\srv\outros' 0; [IO.File]::WriteAllText((Join-Path $Pasta 'meu.txt'), 'x'); Rodar 2
Ok (-not $R.ContainsKey($Nosso)) 'catalogo sai'; Ok ($R[$Shares].Count -eq 0) 'compartilhamento sai'; Ok ($R.ContainsKey("$Cat\{aaa}")) 'catalogo de terceiro fica'; Ok ([IO.File]::Exists((Join-Path $Pasta 'meu.txt'))) 'arquivo alheio fica'; Ok (-not [IO.File]::Exists((Join-Path $Pasta 'manifest.xml'))) 'manifest sai'
Caso 'desinstalar sem nada'; Novo; $f = Foto; Rodar 2; Tem 'não tinha instalado nada'; Tem 'escolha a primeira opção'; Ok ($Uac -eq 0) 'sem administrador'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'catalogo antigo: S'; Novo; Catalogo 'old' '\\PC\RastreadorAntigo' 1; Rodar 1 S; Ok (-not $R.ContainsKey("$Cat\{old}")) 'antigo sai'; Ok ($R[$Nosso].Flags -eq 1) 'novo entra'
Caso 'catalogo antigo: N'; Novo; Catalogo 'old' '\\PC\RastreadorAntigo' 1; $f = Foto; Rodar 1 N; Tem 'Parei para não prejudicar'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'terceiro em uso'; Novo; Catalogo 'ter' '\\srv\empresa' 1; $f = Foto; Rodar 1; Tem '\\srv\empresa'; Ok ($f -eq (Foto)) 'nada mudou'; Ok ($Uac -eq 0) 'sem administrador'
Caso 'regra da empresa'; Novo; $R[$Pol] = [ordered]@{ x = 1 }; $f = Foto; Rodar 1; Tem 'definidas pela empresa'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'compartilhamento de outra pasta'; Novo; $R[$Shares]['RastreadorFormulas'] = @('Path=/outra'); $f = Foto; Rodar 1; Tem 'apontando para outra pasta'; Ok ($f -eq (Foto)) 'nada mudou'; Rodar 2; Ok ($R[$Shares].Count -eq 1) 'desinstalar nao remove o alheio'
Caso 'instalar, administrador recusado'; Novo; Catalogo 'old' '\\PC\RastreadorAntigo' 1; $global:RecusaUac = $true; Rodar 1 S; Tem 'Já tinha sido feito: arquivos gravados'; Ok (-not $R.ContainsKey($Nosso)) 'sem catalogo pela metade'; Ok ($R.ContainsKey("$Cat\{old}")) 'antigo fica'
Caso 'repetir depois da recusa'; $global:RecusaUac = $false; Rodar 1 S; Tem 'Rastreador instalado'; Ok ($R[$Nosso].Flags -eq 1) 'catalogo'
Caso 'sem internet'; Novo; $global:Rede = 'fora'; $f = Foto; Rodar 1; Tem 'Nada foi alterado.'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'arquivo errado'; Novo; $global:Rede = '<html/>'; $f = Foto; Rodar 1; Tem 'não é o manifest'; Tem 'Nada foi alterado.'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'nome com apostrofo, espaco e acento'; Novo "Zé d'Ávila"; Rodar 1; Tem 'Rastreador instalado'; Ok ($Acesso -eq "PC\Zé d'Ávila") 'conta'; Rodar 2; Ok ($R[$Shares].Count -eq 0) 'sai'
Caso 'Excel aberto: cancelar'; Novo; [void]$global:Excel.Add(1); $f = Foto; Rodar 1 C; Tem 'Cancelado'; Ok ($f -eq (Foto)) 'nada mudou'
Caso 'Excel de outra sessao'; Novo; [void]$global:Excel.Add(2); Rodar 1; Tem 'Rastreador instalado'
Caso 'sair'; Novo; $f = Foto; Rodar 3; Ok ($f -eq (Foto)) 'nada mudou'
& "$M\Remove-Item" -LiteralPath $global:Tmp -Recurse -Force
if ($Falhas) { [Console]::WriteLine("$Falhas de $N conferencias falharam."); exit 1 }
[Console]::WriteLine("simulacao: $N conferencias ok")
