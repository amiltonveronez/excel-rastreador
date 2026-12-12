# Rastreador de Fórmulas para Excel

Suplemento (add-in) para auditar modelos no Excel. Ele abre um painel lateral que mostra, para a célula analisada:

- **A fórmula decomposta.** As referências aparecem coloridas e clicáveis, e cada uma vem com o valor atual.
- **De onde vem** (precedentes) e **Para onde vai** (dependentes), em abas, com uma célula por linha. Intervalos como B8:D8 aparecem como subtítulo, com as células logo abaixo.
- **Navegação nível a nível com trilha.** Você entra em uma célula com › (ou duplo clique) e volta clicando na trilha do topo.
- **Teclado** (com o painel em foco): ↑ ↓ escolhem, → entra, ← volta, Enter vai até a célula, Tab troca a aba.
- **Modelos grandes:** agrupamento por aba, filtro e "mostrar mais".
- **Alertas de auditoria:** número fixo dentro da fórmula, uso de INDIRECT/OFFSET (que o Excel não rastreia), links para outros arquivos.

## Segurança e privacidade

- Não usa macros. As planilhas continuam .xlsx e nada fica gravado nelas.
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

- Não rastreia links para outras pastas de trabalho, porque o Excel não fornece essa informação aos suplementos.
- Referências criadas por INDIRECT e OFFSET não são seguidas. O painel avisa quando a fórmula usa essas funções.
- Quando um nível tem intervalos muito grandes, a lista mostra no máximo 100 células por intervalo e 200 itens por nível.

## Teste

O arquivo `Exemplo-Rastreador.xlsx` é um mini modelo fictício, com a aba Leia-me trazendo um roteiro de teste.
