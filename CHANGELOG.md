# Histórico de versões do Rastreador de Fórmulas

Cada versão traz o que mudou, o que foi decidido e o roteiro de teste no Excel. O código de cada versão está no histórico do GitHub (commits); o site publica sempre a versão atual da pasta `docs/`.

## Instalador 1.2.1 (22/12/2026), suplemento 5.6 sem troca

**Mudou**
- Um instalador só. Saíram o instalador do piloto (`Rastreador-Instalador-5.6.cmd`) e a cópia fixa `docs/v5.6/`, que só ele usava. Todos recebem sempre a versão mais recente.
- Desinstalar: a mensagem explica o que fazer depois do Reset. Teste real: o erro do atalho some, e o Excel passa a perguntar entre o comando dele e o do Rastreador, porque ainda guarda o registro do suplemento. A saída é escolher a opção do próprio Excel.

**Decidido**
- Teclas Ctrl+Q e Ctrl+Shift+Q mantidas, sem tratar conflito com outros suplementos que usem as mesmas.

## Instalador 1.2 (22/12/2026), suplemento 5.6 sem troca

**Corrigido**
- O 1.1 apagava o cache de suplementos do Office a cada execução. No teste real, isso tirava o botão da guia Página Inicial e os atalhos paravam até refazer o "Add". O 1.2 não mexe no cache, que também guarda dados de outros suplementos web.
- Se já está tudo atualizado, o instalador não altera nada.
- Se o catálogo do Rastreador foi desmarcado em "Show in Menu", o instalador marca de novo.

**Proteção de outros suplementos**
- O Excel mostra uma pasta compartilhada por vez. Se outra já está em uso, o instalador para antes de alterar algo. Também para se a empresa define regras de suplementos ou se o nome do compartilhamento já é usado por outra pasta.
- Desinstalar remove só o que o instalador criou. A permissão de administrador vem primeiro: se for recusada, nada muda.

**Clareza**
- Em caso de erro, a mensagem diz o que já foi feito, ou que nada foi alterado.
- Atalho com "This add-in could not be started": o comando do Excel "Reset Office Add-in Shortcut Preferences" resolveu no teste real. O instalador mostra essa orientação.

**Testes**
- `test/instalador.sim.ps1` executa o instalador inteiro com registro, compartilhamento, administrador e internet simulados (precisa do PowerShell 7). Não substitui o teste no Windows, que usa a versão 5.1.

**Resultado no Windows real (22/12/2026)**
- Itens 1 e 3 do roteiro: conforme esperado.
- Itens 2 e 5: funcionaram. O botão não apareceu ao abrir o Excel, mas voltou ao usar o atalho, sem "Add". Provável causa: o Excel ainda lembrava da instalação anterior. Numa primeira instalação, conte com o "Add".
- Item 4: o botão sumiu, mas o atalho ainda mostrou "This add-in could not be started". O registro do atalho fica guardado no Excel, e apagar o cache inteiro atingiria outros suplementos. Falta testar se o Reset resolve isso depois de desinstalar.

**Limites**
- Não existe forma documentada de o instalador fazer o "Add" ou o Reset no lugar da pessoa.
- Se uma versão futura mudar o botão, a Microsoft avisa que cada usuário precisa adicionar o suplemento de novo.

**Roteiro de teste** (com o Rastreador já funcionando)
1. Feche o Excel, rode o 1.2 e escolha 1. Esperado: "O Rastreador já está atualizado… Nada foi alterado", sem pedir administrador.
2. Abra o Excel. Esperado: botão na guia Home e os dois atalhos funcionando, sem "Add" nem Reset. Feche e repita.
3. Trusted Add-in Catalogs: desmarque "Show in Menu" do Rastreador, feche o Excel e rode a opção 1. Esperado: "Rastreador atualizado"; a marca volta.
4. Opção 2 e recuse o administrador. Esperado: "Nada foi alterado". Opção 2 de novo e aceite. Esperado: o botão some.
5. Opção 1. Esperado: pede administrador uma vez; depois do "Add", botão e atalhos funcionam (Reset só se o atalho der erro).

## Instalador 1.1 (16/12/2026), suplemento 5.6 sem troca

**Correção no mesmo dia:** a primeira publicação do 1.1 tinha a linha que chama o PowerShell cortada (a janela abria e fechava na hora). Corrigido; o teste automático agora confere o fim da parte .cmd.

**Corrigido**
- O instalador 1.0 registrava o Rastreador como "suplemento de desenvolvedor". No teste real, o Excel não mantinha o botão na guia Página Inicial, mostrava "This add-in could not be started" ao abrir e os atalhos não chegavam, mesmo depois de "Limpar ajustes" e "Ajustar". O 1.1 volta ao método que funcionava (catálogo em pasta compartilhada), agora automático.

**Como funciona agora**
- Baixa o manifest para `%LOCALAPPDATA%\RastreadorFormulas` e compartilha essa pasta como `\\<este computador>\RastreadorFormulas`, com leitura só para o usuário que instalou. Criar e remover o compartilhamento pede permissão de administrador uma vez (o Windows mostra a janela de confirmação). Atualizar não pede.
- Cadastra o catálogo confiável no Excel (`HKCU\...\WEF\TrustedCatalogs\{Id fixo}`, com "mostrar no menu" ligado).
- Remove o registro de suplemento de desenvolvedor deixado pelo 1.0 e oferece remover cadastros antigos de outras pastas do Rastreador.
- Na primeira instalação ainda falta um passo no Excel: Home > Add-ins > More Add-ins > SHARED FOLDER > Rastreador de Fórmulas > Add.

**Roteiro de teste** (no seu PC, que está com o 1.0 instalado)
1. Feche o Excel. Baixe de novo `https://amiltonveronez.github.io/excel-rastreador/instalador/Rastreador-Instalador.cmd` (substitua o arquivo antigo) e dê dois cliques.
2. Escolha 1. Esperado: o Windows pede permissão de administrador (clique em Sim); aparecem "Pasta compartilhada: \\<seu computador>\RastreadorFormulas", "Removido o registro de suplemento de desenvolvedor…" e "Rastreador instalado".
3. Abra `Exemplo-Rastreador.xlsx` e faça o passo indicado: Home > Add-ins > More Add-ins > SHARED FOLDER > Rastreador de Fórmulas > Add. Esperado: só um Rastreador na lista.
4. Aba Testes, célula B5 (INDEX/MATCH): Ctrl+Q abre o painel; com o painel aberto, Ctrl+Shift+Q troca para "Para onde vai".
5. Feche o Excel por completo e abra de novo. Esperado: o botão Rastrear Fórmulas continua na guia Home, sem a mensagem "could not be started", e Ctrl+Q funciona.
6. Rode o instalador de novo e escolha 1. Esperado: "Rastreador atualizado", sem pedir administrador.
7. Opcional: escolha 2 (desinstalar). Esperado: pede administrador para remover o compartilhamento; "Removido: cadastro no Excel, pasta compartilhada, pasta RastreadorFormulas"; o Rastreador some do Excel. Depois instale de novo (item 2 e 3).

## Instalador 1.0 (16/12/2026), suplemento 5.6 sem troca

**Novo**
- `docs/instalador/Rastreador-Instalador.cmd`: instala, atualiza ou desinstala o Rastreador só no usuário do Windows, sem administrador e sem pasta compartilhada. Baixa o manifest do site para `%LOCALAPPDATA%\RastreadorFormulas`, cadastra esse arquivo no registro (`HKCU\Software\Microsoft\Office\16.0\WEF\Developer`, valor com o Id do suplemento) e limpa o cache de suplementos do Office. Usa sempre a versão mais recente do site.
- `docs/instalador/Rastreador-Instalador-5.6.cmd`: o mesmo instalador apontando para a cópia fixa `docs/v5.6/` (piloto). Apagar essa pasta desliga todas as instalações feitas com ele.
- O instalador detecta o cadastro antigo por pasta compartilhada (catálogo confiável com "Rastreador" no endereço) e pergunta antes de removê-lo. A pasta e os arquivos dela não são apagados.
- `tools/gerar-instalador.py` gera os instaladores e as pastas de piloto (uma pasta de piloto nunca é sobrescrita). `test/instalador.test.js` confere os arquivos gerados.

**Decidido**
- Script de um clique em vez de pasta compartilhada ou AppSource (loja da Microsoft). A Microsoft documenta esse registro como carregamento para teste (sideload); serve para distribuição local entre pessoas conhecidas.

**Roteiro de teste** (no seu PC, que hoje usa a pasta compartilhada)
1. Feche o Excel. Baixe `https://amiltonveronez.github.io/excel-rastreador/instalador/Rastreador-Instalador-5.6.cmd`. Se o navegador avisar sobre o arquivo, escolha manter. Opcional: clique com o botão direito > Editar (ou abra no Bloco de Notas) para ler o script.
2. Dê dois cliques no arquivo. Se aparecer "O Windows protegeu o computador", clique em Mais informações > Executar assim mesmo. Esperado: a janela mostra "canal: piloto 5.6", "não instalado por este instalador" e "Também existe o cadastro antigo por pasta compartilhada".
3. Escolha 1. Quando perguntar sobre o cadastro antigo, responda S. Esperado: "Cadastro antigo removido", "Cache… limpo" e "Rastreador instalado (manifest 1.4.0.0, canal piloto 5.6)".
4. Abra `Exemplo-Rastreador.xlsx`, aba Testes, célula B5 (INDEX/MATCH). Esperado: um só botão do Rastreador na guia Home; Ctrl+Q abre o painel; a ajuda mostra a versão 5.6. Se o Excel perguntar sobre os atalhos, escolha o Rastreador.
5. Feche o Excel. Baixe e rode `Rastreador-Instalador.cmd` (sem número), escolha 1. Esperado: "Rastreador atualizado (manifest 1.4.0.0 -> 1.4.0.0, canal mais recente)". Abra o Excel e repita o item 4.
6. Com o Excel aberto, rode `Rastreador-Instalador.cmd` e escolha 2. Esperado: pede para fechar o Excel e espera. Feche, tecle Enter. Esperado: "Removido: registro do suplemento, pasta RastreadorFormulas". Abra o Excel: o Rastreador não aparece.
7. Rode `Rastreador-Instalador.cmd` de novo e escolha 1, para continuar usando.

## 5.6 (16/12/2026), manifest 1.4 (sem troca)

**Corrigido**
- Linhas ou colunas inseridas/excluídas durante o rastreamento: a trilha e a célula analisada acompanham a mudança (por exemplo, Tabela!B254 vira Tabela!B255 quando se insere uma linha acima) e o painel relê a célula no novo endereço. Antes, o painel continuava apontando para o endereço antigo e podia reexibir e depois ocultar uma linha que não era a original.
- Antes de reexibir uma linha ou coluna, o painel confere no Excel se ela está mesmo oculta; só guarda para "ocultar de novo" o que ele realmente mostrou.
- Frase repetida no aviso de célula sem fórmula ("Em \"Para onde vai\"…" aparecia duas vezes). Os testes automáticos agora acusam qualquer frase repetida nos avisos do painel.

**Roteiro de teste**
1. Repita o item 5 da 5.5: oculte Tabela!254, em Testes!B5 clique em "↳ Tabela!B254", insira uma linha na linha 10 da Tabela. O topo do painel passa a mostrar Tabela!B255 (mesmo valor 259) e "ocultar de novo: linha 255". Clique em "ocultar de novo" e depois, várias vezes, nas linhas de "De onde vem" e em "ocultar de novo": só a linha 255 (P250) deve sumir; nenhuma outra.
2. Premissas!B3: a mensagem de "De onde vem" aparece sem frase repetida.

## 5.5 (15/12/2026), manifest 1.4 (sem troca)

Revisão final antes do instalador (revisão técnica e de experiência do usuário).

**Segurança do arquivo**
- "Ocultar de novo" passa a ocultar item por item. Se uma aba foi renomeada, apagada ou protegida, os outros itens ainda voltam a ficar ocultos, e o painel avisa o que não deu.
- Linhas e colunas inseridas ou excluídas enquanto você rastreia: o painel acompanha a mudança e não oculta a linha ou coluna errada depois.
- Abas "muito ocultas" (escondidas pelo editor de macros) não são mais mostradas; o painel avisa e continua exibindo os dados.
- Itens que ficaram visíveis de uma sessão anterior: o painel pergunta antes de ocultar ("Ocultar" / "Deixar visível").
- Editar fórmula: antes de gravar, o painel relê a célula; se ela mudou no Excel, nada é alterado.

**Estabilidade e resultados**
- "Até o fim" para ao entrar em outra célula, voltar, fazer nova análise ou esconder o painel.
- "Para onde vai" + "Até o fim": se o Excel não responder para uma célula, ela não aparece como destino final; o painel avisa que o resultado pode estar incompleto.
- "Seguir seleção" em arquivo lento não confunde mais a navegação do painel com um clique seu.
- Texto com número (por exemplo "Taxa "&10,5) mostra a vírgula decimal nos resultados parciais.
- Referências de matriz dinâmica (A1#) passam a valer pelo intervalo inteiro, não só pela primeira célula.
- ↻ espera o "ocultar de novo" terminar; os atalhos voltam a funcionar se o Excel não responder a uma abertura do painel.

**Clareza**
- Avisos amarelos mais curtos ("Aba Oculta reexibida. Volta a ficar oculta ao sair…") e que somem sozinhos em alguns segundos. Erros e perguntas continuam até você agir.
- Um termo só: "input" (o cartão da célula dizia "valor digitado").
- Ajuda (ⓘ) com "Começo rápido", legenda das etiquetas e a seção de problemas com atalhos no fim; teclas R e F incluídas.
- Aviso de atualização da instalação mais curto; depois de fechado, não volta para a mesma versão.
- Erro ao editar fórmula sem detalhe técnico (fica ao passar o mouse). Contagem das abas e o traço "—" com explicação ao passar o mouse.
- Acessibilidade: contraste maior nos textos cinza, contorno visível no foco do teclado, nomes nos botões de ícone para leitores de tela.

**Excel em português**
- Os nomes das funções aparecem como na barra de fórmulas do seu Excel (por exemplo ÍNDICE e CORRESP num Excel em português). Com isso, o duplo clique no editor também seleciona o trecho certo.

**Roteiro de teste** (baixe de novo o Exemplo-Rastreador.xlsx: ele ganhou a aba MuitoOculta e Testes!B11 e B12)
1. Ajuda (ⓘ): confira o "Começo rápido" e a legenda das etiquetas.
2. Testes!B8: selecione Oculta!B5. O aviso é curto e some sozinho depois de alguns segundos; o botão "ocultar de novo: aba Oculta" continua.
3. Testes!B11 (usa MuitoOculta!B5): selecione a linha de MuitoOculta!B5. O painel não mostra a aba e avisa que ela é "muito oculta"; os dados continuam no painel.
4. Testes!B12: a fórmula ="Taxa "&10,5&"%" mostra "Taxa 10,5%" no resultado, com vírgula.
5. Linha inserida: em Testes!B5, oculte a linha 254 da aba Tabela, entre na célula retornada (↳ Tabela!B254) para a linha aparecer, depois insira uma linha acima (na linha 10 da Tabela) e clique em "ocultar de novo": deve ocultar a linha certa (agora a 255).
6. Qualquer célula com input: o cartão diz "input" (e não "valor digitado").

## 5.4 (15/12/2026), manifest 1.4 (sem troca)

Ajustes do teste da 5.3.

**Mudou**
- "Célula retornada" agora fica na própria linha da função, como etiqueta "↳ Tabela!B254" (antes era uma linha separada). Vale igual para INDEX, VLOOKUP, HLOOKUP e XLOOKUP, na célula analisada ou numa parte da fórmula. Clique na etiqueta (ou tecla R com a linha selecionada) para entrar na célula. Com "?", o painel não conseguiu conferir o valor.
- Aba oculta mais visível: linhas que apontam para uma aba oculta ganham a etiqueta "aba oculta" (e "aba reexibida" depois que o painel mostra a aba); ao mostrar, aparece um aviso; o botão do topo diz o que vai ocultar ("ocultar de novo: aba Oculta"; com vários itens, a lista aparece ao passar o mouse).

**Corrigido**
- Intervalos com colunas ou linhas ocultas (por exemplo Tabela!A:A com a coluna A oculta): ao chegar no intervalo, o painel mostra as colunas e linhas ocultas que ele cobre e oculta de novo depois, como já fazia com células.

**Roteiro de teste** (o arquivo de exemplo é o mesmo da 5.3)
1. Testes!B5, B6 e B7: a etiqueta "↳ Tabela!B254" (ou B124) aparece na primeira linha, à direita da fórmula, e não há mais linha "célula retornada". Clique nela: entra em Tabela!B254. Volte (←) e teste a tecla R.
2. Testes!B8: antes de navegar, a linha Oculta!B5 tem a etiqueta "aba oculta". Ao selecioná-la, aparece o aviso, a etiqueta vira "aba reexibida" e o botão do topo mostra "ocultar de novo: aba Oculta".
3. Oculte a coluna A da aba Tabela. Testes!B10, "De onde vem": selecione a linha Tabela!A:A. A coluna aparece, o aviso explica, e "ocultar de novo: coluna Tabela!A" a esconde de novo.

## 5.3 (15/12/2026), manifest 1.4 (sem troca)

Ajustes do teste da 5.2.

**Mudou**
- Aba oculta: ao navegar até uma célula de aba oculta, o painel mostra a aba (como já faz com linhas e colunas), e ela volta a ficar oculta ao fechar o painel, numa nova análise ou em "ocultar de novo". Se a estrutura da pasta estiver protegida, aparece um aviso.
- "Até o fim" e listas de células: valores digitados (inputs) vizinhos, a partir de 5 células, viram um bloco (por exemplo A5:A3004, "3.000 inputs · bloco"), que abre com ▸.

**Corrigido**
- SUMIFS/COUNTIFS com colunas inteiras (Tabela!B:B e Tabela!A:A): o Excel informa as duas colunas juntas (A:B), e o painel mostrava isso como "Outras células usadas". Agora compara por área e não mostra mais.
- "1 células" passou a "1 célula".

**Roteiro de teste** (baixe de novo o Exemplo-Rastreador.xlsx no site)
1. Testes!B10 (SUMIFS com colunas inteiras), "De onde vem": só Tabela!B:B, Tabela!A:A e nada de "Outras células usadas".
2. Testes!B8 (usa Oculta!B5): clique na linha de Oculta!B5. A aba Oculta aparece e o Excel vai até ela; no topo surge "ocultar de novo (1)". Clique nele (ou feche o painel): a aba some de novo.
3. Testes!B9 (ou Acumulado!B3004), "De onde vem" + "Até o fim": a lista mostra uma linha "Acumulado!A5:A3004 · 3.000 inputs · bloco"; ▸ abre as células.
4. Premissas!B3, "Para onde vai" + "Até o fim": continua com 2 destinos finais.

## 5.2 (15/12/2026), manifest 1.4 (sem troca)

Itens da revisão independente e "Até o fim" por etapas também em "Para onde vai".

**Mudou**
- "Até o fim" em "Para onde vai": agora também mapeia por etapas, sem travar o Excel, com a lista crescendo aos poucos e "Mapeamento concluído" no fim. Destino final = célula que ninguém mais usa.
- "Até o fim" em "De onde vem" mais rápido em somas corridas (cada linha somando do topo): o painel só lê a parte que ainda não leu. Áreas grandes são lidas em blocos, colunas inteiras são cortadas na área usada da aba, e o que o painel não consegue ler pela fórmula (INDIRECT, OFFSET, tabelas, matrizes dinâmicas) é perguntado ao Excel em lotes.
- Arquivo de exemplo (Exemplo-Rastreador.xlsx) ganhou as abas Testes, Tabela, Acumulado e Oculta, com uma célula para cada item do roteiro.

**Corrigido**
- Links para outro arquivo com o caminho entre aspas ('C:\pasta\[Arquivo.xlsx]Aba'!A1) passam a ser reconhecidos como externos.
- Fórmulas longas em linhas: o espaço que significa interseção (A1:C3 B2:B9) não some mais.
- VLOOKUP/HLOOKUP com o 4º argumento vazio (…;2;) é tratado como busca exata, como o Excel faz.
- INDEX numa área com várias linhas e colunas, informando só a linha: não mostra mais uma "célula retornada" errada.
- "Mesma lógica": nomes de aba entre aspas que parecem referências (como 'R2 Dados') não confundem mais o agrupamento.
- "Desfazer alteração": se a célula foi alterada no Excel depois da edição feita no painel, o painel avisa e pede um segundo clique antes de sobrescrever.
- Ir para uma célula em aba oculta: mensagem clara em português em vez de erro técnico.
- Mensagens de erro mais claras (célula ou aba apagada, área grande demais, aba protegida, Excel em modo de edição).
- Números com separador de milhar em "Mostrar mais", "Outras células usadas" e contagens.
- Filtro espera uma pausa na digitação antes de refazer a lista.
- Arquivo ainda não salvo: o painel não guarda a lista de linhas reexibidas (não há como saber qual arquivo é).
- "Para onde vai" com área de mais de 10 mil células: lê o começo em vez de pular a área inteira.
- Removida a limpeza de destaques das versões 3.1 a 4.1 na abertura (não é mais necessária).
- Dica do botão na faixa de opções cita os atalhos atuais (Ctrl+Q e Ctrl+Shift+Q). Só aparece se o manifest for reinstalado; não é preciso trocar agora.

**Roteiro de teste** (baixe de novo o Exemplo-Rastreador.xlsx no site)
1. Testes!B5 (INDEX com MATCH em outra aba), "De onde vem": a primeira linha abaixo da célula é "célula retornada: Tabela!B254", valor 259, e › leva até ela.
2. Testes!B6 (INDEX com número fixo): mesma coisa, Tabela!B254.
3. Testes!B7 (VLOOKUP com o 4º argumento vazio): "célula retornada: Tabela!B124", valor 129.
4. Testes!B8 (usa Oculta!B5): clique na linha de Oculta!B5. Deve aparecer a mensagem de aba oculta, sem erro técnico.
5. Testes!B9 ou Acumulado!B3004, "De onde vem" + "Até o fim": deve terminar em poucos segundos com 3.000 inputs.
6. Premissas!B3, "Para onde vai" + "Até o fim": a lista cresce e termina com 2 destinos finais, DRE!C12 e 'Fluxo de Caixa'!B11; a aba mostra "(2 finais)".
7. Desfazer seguro: em DRE!C8, edite a fórmula no painel (por exemplo troque 1,05 por 1,06) e aplique. Depois digite outro valor direto em DRE!C8 no Excel e clique em "Desfazer alteração": o painel avisa e só volta na segunda vez.
8. Num modelo grande seu, repita "Até o fim" nos dois sentidos e compare tempo e contagens com a 5.0.

## 5.1 (14/12/2026), manifest 1.4 (sem troca)

**Corrigido**
- "Célula retornada" não aparecia quando o Excel não devolve ao painel o resultado do INDEX (acontece com intervalos em outra aba). Agora, na célula analisada, a conferência usa o próprio valor da célula; em partes internas da fórmula, sem como conferir, a linha aparece como "célula indicada (não conferida)".

**Roteiro de teste**
1. Uma célula com =INDEX(Aba!X1:X400;MATCH(...)) e outra com o MATCH trocado por um número: abra "De onde vem"; a primeira linha abaixo da célula deve ser "célula retornada: …", com o mesmo valor, e › leva até ela.

## 5.0 (14/12/2026), manifest 1.4 (sem troca)

Ajustes do teste em modelos grandes.

**Mudou**
- "Até o fim" em "De onde vem": em vez de uma única consulta ao Excel (que chegou a travar o Excel por cerca de 10 minutos num modelo grande), o painel mapeia a cadeia por etapas, lendo as fórmulas. O Excel fica livre entre as etapas, os inputs aparecem à medida que são encontrados ("Mapeando…"), e no fim aparece "Mapeamento concluído em N s". Desligar "Até o fim" (botão ou F) para. Limite de segurança: 500 mil células.
- Com "Até o fim" ligado, o número de cada aba conta o fim da cadeia: "(5 inputs)", "(88 finais)".
- Grupo "mesma lógica": fórmulas iguais em que uma referência fixa ($) muda junto com a linha ou coluna (por exemplo $Z$8, $Z$9...) aparecem juntas, com etiqueta amarela e aviso de que vale conferir.
- Fórmulas longas (mais de 90 caracteres): um argumento por linha, com recuo por nível; "Mostrar em uma linha" volta ao texto corrido.
- INDEX, VLOOKUP, HLOOKUP e XLOOKUP: a árvore mostra a "célula retornada" (de onde veio o valor), com › para entrar nela. Só aparece quando o valor da célula confere com o resultado.

**Roteiro de teste**
1. No modelo que travou, a mesma célula com INDEX/MATCH, "De onde vem" + "Até o fim": o Excel deve continuar respondendo, a lista cresce aos poucos e termina com "Mapeamento concluído". Compare o número de inputs com o da versão anterior. Teste também desligar no meio (F).
2. Com "Até o fim" ligado, o número nas abas muda para inputs/finais.
3. O input com milhares de dependentes: a coluna que antes vinha célula a célula vira um grupo "mesma lógica".
4. A fórmula longa de fluxo de caixa: aparece em linhas; teste "Mostrar em uma linha".
5. Células com INDEX/MATCH: abra a árvore e veja a "célula retornada"; › leva até ela.

## 4.9 (14/12/2026), manifest 1.4 (sem troca)

**Corrigido**
- Abas com acento sem aspas na fórmula (por exemplo =Preço!B18): o Rastreador lia só "o!B18", não achava a célula e mostrava a mesma referência de novo em "Outras células usadas". Agora nomes de abas e nomes definidos com acento (Preço, Seção, Ação) são lidos inteiros.

**Roteiro de teste**
1. Numa célula com fórmula do tipo =Aba!B18, em que o nome da aba tem acento, "De onde vem" deve mostrar só a célula, com o valor, sem o bloco "Outras células usadas".

## 4.8 (14/12/2026), manifest 1.4 (sem troca)

**Resultado da 4.7:** atalhos funcionando. Na primeira vez, o Excel pergunta qual comando usar (Ctrl+Q: Análise Rápida; Ctrl+Shift+Q: um comando do próprio Excel). O suplemento não consegue pular essa pergunta; ela aparece uma vez por usuário.

**Regra para versões futuras:** nunca dar outra tecla ou outro papel a um nome interno de comando já publicado. Se as teclas mudarem, criar nomes novos. Conflitos com outros comandos se resolvem na pergunta do Excel, sem trocar o manifest.

**Mudou**
- "Acompanhar a planilha" virou "Seguir seleção".
- Ajuda: "Limpar ajustes" em linha própria.
- Linha de baixo do painel: em "Para onde vai", a referência à célula analisada fica em negrito, como na lista.

**Roteiro de teste**
1. Barra de cima numa linha só na sua largura de sempre.
2. ⓘ: os dois botões dos atalhos em linhas separadas.
3. Receita!C5, "Para onde vai", desça até D5: na linha de baixo, C5 em negrito.

## 4.7 (14/12/2026), manifest 1.4 (trocar)

**Diagnóstico (com revisão de um subagente)**
- A ajuda mostrou "Para onde vai = nenhum": o Excel guardou uma escolha antiga para Ctrl+Shift+Q. Na versão com manifest 1.2, Ctrl+Shift+Q era "De onde vem"; o comando tinha o mesmo nome interno e a escolha sobreviveu à troca de manifest e à limpeza do cache (o cache não guarda essas escolhas; elas ficam nas configurações do Office do usuário).
- Ctrl+Shift+Q abria mas não fechava: provavelmente uma tecla chamava o painel duas vezes (a segunda chamada reabria o painel).
- Ctrl+Q também é atalho do próprio Excel (Análise Rápida, ou Quick Analysis); por isso o Excel pode perguntar qual usar.

**Mudou**
- Manifest 1.4: comandos com nomes internos novos (RastreadorPrecedentes e RastreadorDependentes), sem as escolhas antigas. Teclas iguais: Ctrl+Q e Ctrl+Shift+Q. Com o manifest 1.4, os nomes antigos são só registrados e ignorados.
- Uma tecla, uma ação: chamada repetida em menos de 0,35 s, ou enquanto a anterior roda, é ignorada.
- Ajuda (ⓘ): últimos 6 atalhos recebidos (com "repetido" ou "nome antigo" quando ignorados), nomes antigos ainda registrados, teclas usadas também por outro comando, e o botão "Limpar ajustes" (apaga o que "Ajustar" guardou).
- Rollback: manifest-1.3.xml (manifest 1.2 e shortcuts-v2.json removidos).

**Roteiro de teste**
1. No Excel, na caixa de pesquisa (Alt+Q), digite "Reset Office Add-ins shortcut preferences" e execute.
2. Abra o painel, ⓘ, clique em "Limpar ajustes".
3. Feche o Excel. Baixe o manifest.xml 1.4 do site e substitua o da pasta compartilhada.
4. Abra o Excel. O aviso azul some se o manifest novo foi lido (se não sumir: Home > Add-ins > More Add-ins > SHARED FOLDER > Rastreador).
5. Numa célula com fórmula: Ctrl+Q. Se o Excel perguntar entre Quick Analysis e Rastreador, escolha Rastreador. Depois Ctrl+Shift+Q e responda igual.
6. Aperte cada atalho duas vezes: a segunda fecha. Ctrl+Q e depois Ctrl+Shift+Q na mesma célula: troca a aba.
7. ⓘ: os dois atalhos devem ter tecla; mande print da linha "Atalhos ativos agora" e dos "Últimos atalhos recebidos".

## 4.6 (14/12/2026), manifest 1.3 (sem troca)

**Mudou**
- Ajuda (ⓘ): mostra os atalhos que o Excel realmente tem para o Rastreador e o último atalho recebido, com o botão "Ajustar para Ctrl+Q / Ctrl+Shift+Q", que pede ao Excel para usar essas teclas sem depender do cache.
- Esc com linhas/colunas reexibidas pelo painel: o painel pergunta (Enter oculta de novo e fecha; Esc mantém visíveis e fecha). Fechar no X, nova análise e "ocultar de novo" continuam ocultando.

**Roteiro de teste**
1. ⓘ: leia a linha "Atalhos ativos agora" e me diga o que aparece. Depois clique em "Ajustar para Ctrl+Q / Ctrl+Shift+Q", feche a ajuda, clique numa célula da planilha e teste os dois atalhos.
2. Se ainda falhar: ⓘ de novo, veja o "Último atalho recebido" logo depois de apertar cada atalho.
3. Oculte uma coluna, navegue até ela (ela aparece), aperte Esc: a pergunta aparece. Teste Enter numa vez e Esc na outra.

## 4.5 (13/12/2026), manifest 1.3 (sem troca)

**Mudou**
- Linhas e colunas ocultas (opção escolhida: reexibir automaticamente). A etiqueta "oculta" já aparece ao abrir a lista. Ao chegar na célula, o Rastreador mostra a linha ou coluna, que fica visível enquanto você rastreia (etiqueta "reexibida"). Tudo volta a ficar oculto ao fechar ou esconder o painel, numa nova análise ou no botão "ocultar de novo (N)", no topo. Se o Excel fechar antes, o painel oculta de novo na próxima vez que for aberto nesse arquivo.
- Fórmulas que usam um nome (por exemplo TaxRate) também mostram o nome em negrito quando ele aponta para a célula analisada.

**Roteiro de teste**
1. Se Ctrl+Shift+Q ainda abrir "De onde vem": File > Options > Trust Center > Trust Center Settings > Trusted Add-in Catalogs, marque "Next time Office starts, clear all previously-started web add-ins cache", clique OK e reinicie o Excel. Depois: Ctrl+Q abre "De onde vem", Ctrl+Shift+Q abre "Para onde vai", e repetir o atalho fecha o painel.
2. Oculte a coluna C da DRE e analise Premissas!B4 em "Para onde vai": C10 já deve aparecer com "oculta". Desça até ela: a coluna aparece, a etiqueta vira "reexibida" e surge "ocultar de novo (1)" no topo. Continue navegando e entre na C10: a coluna continua visível.
3. Esc (ou "ocultar de novo"): a coluna volta a ficar oculta.
4. Em "Para onde vai" da Premissas!B4, "TaxRate" aparece em negrito nas fórmulas.
5. Acompanhar a planilha: ligue, feche o painel no X, clique em outras células e reabra. O painel deve continuar na célula de antes de fechar.

## 4.4 (13/12/2026), manifest 1.3

**Mudou**
- Atalhos: Ctrl+Q abre "De onde vem" e Ctrl+Shift+Q abre "Para onde vai" (manifest 1.3). Repetir o atalho fecha o painel; o outro atalho troca a aba, inclusive em células de input.
- Mesmo layout nas duas abas: endereço, fórmula, etiquetas e valor, na mesma ordem e com as mesmas cores. As duas começam pela célula analisada.
- "Para onde vai": o trecho de cada fórmula que aponta para a célula analisada fica em negrito.
- "De onde vem": filtro quando a árvore aberta passa de 15 linhas.
- Casas decimais e separadores no formato do computador em todas as fórmulas exibidas (1,05 e ";").
- Duplo clique em qualquer ponto da fórmula abre o editor, com o trecho clicado já selecionado.
- Linhas e colunas ocultas: etiqueta "oculta", que vira "reexibir" ao passar o mouse. O clique reexibe; ao sair da linha, volta a ocultar.
- Barra do painel com ↻ (recarregar e reiniciar) e ⓘ (ajuda organizada, com a versão). O rodapé saiu.
- "Até o fim": "origens finais" passou a se chamar "inputs". Os destinos finais são confirmados com o Excel (nomes, colunas inteiras e tabelas incluídos). Desligar o botão cancela o cálculo. A cadeia circular é identificada.
- Voltar pela trilha mostra o nível como você deixou (ramos abertos, grupos, linha destacada), sem reler a planilha. Qualquer alteração na planilha descarta o que estava guardado.
- "Para onde vai" lê as células em blocos (até 10.000), e as fórmulas copiadas ficam todas agrupadas.
- Com o painel escondido, "Acompanhar a planilha" fica em pausa.
- ↻ recarrega também os arquivos de código, não só a página.

**Decidido**
- Um único painel com abas. Painéis separados não funcionam junto com os atalhos.
- Nada é gravado na planilha sem um clique seu: "Aplicar" no editor e "reexibir" nas ocultas.

**Roteiro de teste**
1. Troque o manifest.xml na pasta compartilhada (versão 1.3), reinicie o Excel e confira que o aviso azul sumiu.
2. Ctrl+Q numa célula com fórmula. Na primeira vez, o Excel pergunta entre a Análise Rápida e o Rastreador: escolha o Rastreador. Depois, Ctrl+Shift+Q na mesma célula (deve trocar de aba) e Ctrl+Shift+Q de novo (deve fechar o painel).
3. O mesmo numa premissa (input): Ctrl+Q deve abrir em "De onde vem".
4. DRE!C8: a fórmula e o aviso amarelo mostram 1,05. Dê duplo clique no 1,05 e depois no fundo cinza da caixa.
5. Premissas!B4 em "Para onde vai": a referência aparece em negrito; os layouts das duas abas devem estar iguais.
6. Oculte uma coluna (por exemplo DRE!C), navegue até uma célula dela, passe o mouse em "oculta", clique, e depois mude de linha: a coluna deve voltar a ficar oculta.
7. Entre em dois níveis, abra ramos e volte com ←: tudo deve estar como você deixou, e rápido.
8. "Até o fim" nas duas abas; ligue e desligue no meio do cálculo, num modelo grande.
9. ⓘ e ↻ no canto da barra; Esc fecha a ajuda e depois o painel.

## 4.3 (13/12/2026)
- "Para onde vai" começa pela célula analisada, e ← volta para ela. Esc esconde o painel. Repetir o atalho esconde. Botão Recarregar.

## 4.2 (13/12/2026), manifest 1.2
- Destaque lilás removido: tudo o que é pintado entra no Ctrl+Z, e não existe destaque só visual.
- Atalhos Ctrl+Shift+Q / Ctrl+Shift+W e aviso no painel quando há manifest novo.
- Dependentes com a mesma fórmula copiada agrupados. Botão "Até o fim".

## 4.1 (12/12/2026)
- Fórmula que é só uma referência (=DRE!C11) passou a mostrar a célula de destino. O Excel acompanha ao entrar e voltar. A aba é mantida ao navegar. Menos alertas falsos de número fixo (dígitos do ROUND, índice do VLOOKUP).

## 4.0 (12/12/2026), manifest 1.1
- Edição de fórmula pelo painel (Aplicar, Esc, Desfazer). Primeiros atalhos de teclado (painel compartilhado).

## 3.0 e 3.1 (12/12/2026)
- Árvore da fórmula com o resultado de cada parte, no formato numérico do computador; a primeira linha é a célula.

## 2.0 (11/12/2026)
- Trilha (breadcrumb), uma célula por linha, abas "De onde vem" / "Para onde vai".

## 1.0 (11/12/2026), manifest 1.0
- Primeira versão: precedentes e dependentes diretos, publicada no GitHub Pages e instalada pela pasta compartilhada.
