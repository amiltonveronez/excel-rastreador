# Rastreador de Fórmulas para Excel

Suplemento (add-in) para auditar modelos no Excel. Ele abre um painel lateral que mostra, para a célula analisada:

- **A fórmula** em uma linha, com as referências coloridas e clicáveis.
- **De onde vem** (precedentes): uma árvore que segue a fórmula (função › parâmetros › células), com o resultado de cada parte, parecido com o "Avaliar Fórmula" do Excel. Células citadas pelo Excel que não aparecem no texto da fórmula ficam em "Outras células usadas".
- **Para onde vai** (dependentes): uma célula por linha. Intervalos como B10:D10 aparecem como subtítulo, com as células logo abaixo.
- **O Excel acompanha** o item destacado no painel, inclusive pelas setas do teclado.
- **Navegação nível a nível com trilha.** Você entra em uma célula com › (ou duplo clique) e volta clicando na trilha do topo.
- **Teclado** (com o painel em foco): ↑ ↓ escolhem, → entra, ← volta, Enter vai até a célula, Tab troca a aba.
- **Editar a fórmula pelo painel:** "✎ Editar fórmula" (ou duplo clique numa referência da fórmula). Nada muda até você clicar em **Aplicar**, e "↶ Desfazer alteração" volta a fórmula anterior.
- **Atalhos no Excel** (exigem o manifest.xml da versão 1.3): **Ctrl+Q** abre "De onde vem" da célula selecionada, e **Ctrl+Shift+Q** abre "Para onde vai". Repetir o atalho fecha o painel; o outro atalho troca a aba. Se o Excel perguntar qual comando usar, escolha o Rastreador. Para desfazer essa escolha depois: na caixa de pesquisa do Excel (Tell Me), procure "Reset Office Add-in Shortcut Preferences".
- **Fórmulas copiadas juntas:** em "Para onde vai", células com a mesma fórmula copiada (por exemplo DRE!C12:L12) aparecem numa linha só, que abre com ▸ ou →.
- **Até o fim** (botão ou tecla F): em "De onde vem", lista só os inputs (valores digitados que chegam à célula por qualquer caminho); em "Para onde vai", só os destinos finais, confirmados com o Excel. Calcula quando você liga (desligar cancela), com limite de 5.000 células por consulta.
- **Linhas e colunas ocultas:** etiqueta "oculta". Ao chegar na célula, o Rastreador mostra a linha ou coluna enquanto você rastreia e oculta de novo ao fechar o painel, numa nova análise ou em "ocultar de novo". Mostrar e ocultar entram no Ctrl+Z do Excel.
- **Ajuda (ⓘ) e Recarregar (↻)** ficam no canto da barra do painel.
- **Esc esconde o painel.** O botão Rastrear Fórmulas ou um atalho trazem de volta. Nas duas abas, a primeira linha é a célula analisada, e ← leva até ela.
- **Aviso de atualização:** quando há um manifest novo (botão ou atalhos), o painel mostra um aviso com o link dos passos.
- **Modelos grandes:** agrupamento por aba, filtro e "mostrar mais".
- **Alertas de auditoria:** número fixo dentro da fórmula, uso de INDIRECT/OFFSET (que o Excel não rastreia), links para outros arquivos.

## Segurança e privacidade

- Não usa macros. As planilhas continuam .xlsx. O painel só grava na planilha quando você clica em "Aplicar" no editor de fórmula.
- O painel roda em um ambiente isolado (sandbox) do Excel. Ele lê somente a pasta de trabalho aberta e não acessa outros arquivos do computador.
- Os dados da planilha não saem do computador. A única coisa que o painel baixa da internet são os próprios arquivos e a biblioteca oficial da Microsoft (office.js).
- O código é aberto e fica neste repositório.

## Requisitos

Excel do Microsoft 365 para Windows atualizado. Também funciona no Excel para a Web e no Mac.

## Como instalar (uma vez por computador)

1. Baixe o arquivo **manifest.xml** na [página do Rastreador](https://amiltonveronez.github.io/excel-rastreador/) e salve, por exemplo, em Documentos.
2. No Excel, abra qualquer pasta de trabalho.
3. Na guia **Home**, clique em **Add-ins**, no canto direito da faixa de opções. Depois, clique em **More Add-ins** (ou **Get Add-ins**).
   Excel em português: Página Inicial > Suplementos > Mais Suplementos.
4. Na janela que abrir, entre em **My Add-ins** e clique em **Upload My Add-in**. Se não aparecer, procure em **Manage My Add-ins**, no canto da janela.
   Em português: Meus Suplementos > Carregar Meu Suplemento.
5. Clique em **Browse**, escolha o manifest.xml e clique em **Upload**.
6. Vai aparecer o botão **Rastrear Fórmulas**, no grupo **Auditoria** da guia Home. Clique nele para abrir o painel.

Dica: dá para soltar o painel e deixá-lo flutuando. É só arrastar o título dele.

## Como desinstalar

Vá em **Home > Add-ins > More Add-ins > My Add-ins** (em português: Página Inicial > Suplementos > Mais Suplementos > Meus Suplementos). Clique nos três pontinhos (**...**) ao lado de "Rastreador de Fórmulas" e escolha **Remove** (Remover).

## Atualizações

Quando o código é atualizado aqui, o painel passa a usar a nova versão na próxima vez que for aberto. Não precisa reinstalar.

## Limites conhecidos

- O resultado de cada parte da fórmula é calculado assim: células e funções pelo próprio Excel; operadores (+ − × ÷ ^ &, comparações) e IF/IFERROR/IFNA/NOT pelo painel. O que não dá para calcular com segurança (por exemplo LET, LAMBDA, fórmulas de matriz) aparece como "—".
- Não rastreia links para outras pastas de trabalho, porque o Excel não fornece essa informação aos suplementos.
- Referências criadas por INDIRECT e OFFSET não são seguidas. O painel avisa quando a fórmula usa essas funções.
- Intervalos muito grandes: a árvore lista até 200 células por intervalo, e "Para onde vai" mostra 50 por vez (botão "Mostrar mais"). Valores e fórmulas são lidos para até 1.000 células por nível.
- Ao trocar de aba, o Excel pode puxar o teclado para a planilha. O painel tenta pegar o foco de volta; se as setas pararem de responder no painel, clique nele.
- Quando a parte destacada da fórmula envolve mais de uma aba, o Excel seleciona só as células da primeira.
- "Até o fim" em "Para onde vai" confirma com o Excel até 300 candidatas a destino final; acima disso, avisa quantas ficaram sem confirmação.
- Os nomes das funções aparecem em inglês (SUM), mesmo num Excel em português. As casas decimais e os separadores seguem o computador.

## Testes automáticos (para quem mantém o código)

`npm install` e depois `npm test`. Os testes rodam o painel num Excel simulado (jsdom), sem precisar do Excel.

## Teste

O arquivo `Exemplo-Rastreador.xlsx` é um mini modelo fictício, com a aba Leia-me trazendo um roteiro de teste.
