# Rastreador de Fórmulas para Excel

Suplemento (add-in) para auditar modelos no Excel. Ele abre um painel lateral que mostra, para a célula selecionada:

- **A fórmula decomposta.** As referências aparecem coloridas e clicáveis, e cada uma vem com o valor atual. Fórmulas longas são quebradas em linhas por função.
- **Os precedentes**, ou seja, de onde a célula puxa dados, e **os dependentes**, quem usa a célula. Funciona entre abas da mesma pasta de trabalho.
- **Navegação nível a nível.** ▸ abre o próximo nível, um clique leva até a célula e ↳ transforma o item na célula analisada. Os botões ◀ ▶ e Origem refazem o caminho.
- **Alertas de auditoria:** número fixo dentro da fórmula, uso de INDIRECT/OFFSET (que o Excel não rastreia), links para outros arquivos e referências circulares.

## Segurança e privacidade

- Não usa macros. As planilhas continuam .xlsx e nada fica gravado nelas.
- O painel roda em um ambiente isolado (sandbox) do Excel. Ele lê somente a pasta de trabalho aberta e não acessa outros arquivos do computador.
- Os dados da planilha não saem do computador. A única coisa que o painel baixa da internet são os próprios arquivos e a biblioteca oficial da Microsoft (office.js).
- O código é aberto e fica neste repositório.

## Requisitos

Excel do Microsoft 365 para Windows atualizado. Também funciona no Excel para a Web e no Mac.

## Como instalar (uma vez por computador)

1. Baixe o arquivo **manifest.xml** (o link fica na página do repositório) e salve, por exemplo, em Documentos.
2. No Excel, abra qualquer pasta de trabalho.
3. Vá em **Página Inicial > Suplementos** (em inglês: Home > Add-ins) e clique em **Mais Suplementos** ou **Obter Suplementos**.
4. Na janela que abrir, entre em **Meus Suplementos** (My Add-ins) e clique em **Carregar Meu Suplemento** (Upload My Add-in). Às vezes esse link fica em **Gerenciar Meus Suplementos**, no canto da janela.
5. Escolha o manifest.xml e confirme.
6. Vai aparecer o botão **Rastrear Fórmulas** no grupo **Auditoria**, na guia Página Inicial. Clique nele para abrir o painel.

Dica: dá para soltar o painel e deixá-lo flutuando. É só arrastar o título dele.

## Como desinstalar

Vá em **Página Inicial > Suplementos > Mais Suplementos > Meus Suplementos**, clique nos três pontinhos ao lado de "Rastreador de Fórmulas" e escolha **Remover**. Se ele tiver sido instalado por pasta compartilhada, basta apagar o manifest.xml e reiniciar o Excel.

## Atualizações

Quando o código é atualizado aqui, o painel passa a usar a nova versão na próxima vez que for aberto. Não precisa reinstalar.

## Limites conhecidos

- Não rastreia links para outras pastas de trabalho, porque o Excel não fornece essa informação aos suplementos.
- Referências criadas por INDIRECT e OFFSET não são seguidas. O painel avisa quando a fórmula usa essas funções.
- Quando um nível tem intervalos muito grandes, a lista mostra no máximo 100 células por intervalo e 200 itens por nível.

## Teste

O arquivo `Exemplo-Rastreador.xlsx` é um mini modelo fictício, com a aba Leia-me trazendo um roteiro de teste.
