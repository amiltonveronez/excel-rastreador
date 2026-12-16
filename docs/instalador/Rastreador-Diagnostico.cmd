@echo off
rem Rastreador de Formulas - diagnostico do Office (runtime logging).
rem Este arquivo e texto puro: abra no Bloco de Notas para ler antes de executar. Nao precisa de administrador.
rem Opcao 1 liga o registro de diagnostico do Office: cria o valor padrao da chave
rem   HKCU\Software\Microsoft\Office\16.0\WEF\Developer\RuntimeLogging com o caminho do arquivo de log.
rem   Recurso documentado pela Microsoft: https://learn.microsoft.com/office/dev/add-ins/testing/runtime-logging
rem Opcao 2 gera um resumo so com as linhas do Rastreador (Id b9a4835a-d143-4409-9576-dd11c31db28d).
rem Opcao 3 desliga o registro e apaga os arquivos de log.
setlocal
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer\RuntimeLogging"
set "DIR=%LOCALAPPDATA%\RastreadorFormulas\diagnostico"
set "LOG=%DIR%\office-runtime-log.txt"
set "RES=%DIR%\resumo-rastreador.txt"
echo.
echo === Rastreador de Formulas - diagnostico ===
echo   1 - Ligar o registro de diagnostico
echo   2 - Gerar o resumo do Rastreador (depois de reproduzir o erro)
echo   3 - Desligar o registro e apagar os arquivos
echo   4 - Sair
choice /c 1234 /n /m "Escolha 1, 2, 3 ou 4: "
if errorlevel 4 goto fim
if errorlevel 3 goto desligar
if errorlevel 2 goto resumo
:ligar
tasklist /fi "imagename eq EXCEL.EXE" | find /i "EXCEL.EXE" >nul && (echo Feche o Excel antes e rode de novo. & goto fim)
if not exist "%DIR%" mkdir "%DIR%"
reg add "%KEY%" /ve /t REG_SZ /d "%LOG%" /f >nul || (echo Nao consegui gravar no registro. & goto fim)
echo Registro ligado. O log vai para: %LOG%
echo Agora: abra o Excel com uma pasta em branco (nao abra arquivos de clientes),
echo digite 10 em A1 e =A1*2 em B1, selecione B1 e tecle Ctrl+Q ate aparecer o erro.
echo Depois feche o Excel e rode este arquivo de novo com a opcao 2.
goto fim
:resumo
if not exist "%LOG%" (echo Nao achei o log. Ligue com a opcao 1, reproduza o erro no Excel e feche o Excel antes. & goto fim)
powershell -NoProfile -ExecutionPolicy Bypass -Command "$l = Get-Content -LiteralPath $env:LOG; $i = 0; $out = foreach ($x in $l) { $i++; if ($x -match 'b9a4835a|Rastreador|ExtendedOverrides|shortcut|RastreadorPrecedentes|RastreadorDependentes') { '{0}: {1}' -f $i, $x } }; $out | Set-Content -LiteralPath $env:RES -Encoding UTF8; 'Linhas no log: ' + $l.Count + '. Linhas do Rastreador no resumo: ' + @($out).Count"
echo Resumo salvo em: %RES%
echo Vou abrir o resumo no Bloco de Notas. Confira o conteudo antes de me enviar.
start "" notepad "%RES%"
goto fim
:desligar
reg delete "%KEY%" /f >nul 2>&1
if exist "%DIR%" rmdir /s /q "%DIR%"
echo Registro de diagnostico desligado e arquivos apagados.
:fim
echo.
pause
