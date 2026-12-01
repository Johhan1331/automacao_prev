AUTOMACAO_PREV

Automacao dos relatorios SAP, preparacao das pastas e tratamento dos arquivos Excel.

PRE-REQUISITOS

- Acesso a unidade de rede X: com permissao de leitura e gravacao.
- Acesso ao SAP.
- Python 3.14, com o Python Launcher (py).
- Google Chrome instalado.

CONFIGURACAO EM OUTRO NOTEBOOK

1. Copie a pasta automacao_prev para o notebook ou para um local de rede acessivel.
2. Garanta que a unidade X: esteja conectada com a mesma estrutura de pastas.
3. Abra o PowerShell dentro da pasta automacao_prev.
4. Instale as dependencias com o comando:

   py -3.14 -m pip install -r "INSTRUÇÕES\requirements.txt"

5. Execute executar_automacao.bat com duplo clique.

O arquivo BAT procura o Python instalado localmente e nao depende do nome do usuario do Windows.

COMO EXECUTAR

1. Abra executar_automacao.bat.
2. Informe o usuario do SAP antes do sufixo @icatuseguros.com.br.
3. Informe a senha.
4. Informe as datas no formato DD.MM.AAAA. Datas futuras sao permitidas.
5. Clique em Iniciar automacao.

Marque ao menos uma empresa (1010 ou 1013). Se os dados ou a selecao estiverem invalidos, a aplicacao informa o problema antes de iniciar.

DURANTE A EXECUCAO

E permitido usar o computador normalmente: abrir outros programas, ler e-mails, trabalhar em documentos e usar o navegador para outras tarefas.

Nao faca estas acoes ate aparecer a mensagem de conclusao:

- Nao feche a janela da automacao.
- Nao feche o Chrome aberto pela automacao.
- Nao clique ou digite na tela do SAP usada pela automacao.
- Nao abra outra automacao ao mesmo tempo.
- Nao coloque o computador em suspensao, hibernacao ou desligamento.
- Nao mova, renomeie ou abra os arquivos que estao sendo gerados.

Para interromper uma execucao, use o botao Cancelar execucao e aguarde a confirmacao.

ARQUIVOS E REGRAS DOS RELATORIOS

Os arquivos sao salvos em:

X:\Comum-PagamentosDiarios

Os relatorios gerais usam o horario de inicio da automacao (8H antes das 11:00 e 11H a partir das 11:00). Reexecucoes criam nomes sequenciais, como RELATORIO SEG 8H 1.xlsx e RELATORIO SEG 8H 2.xlsx, sem substituir os anteriores. Nao apague esses arquivos.

Em DEVOLUCAO IS, entram documentos 65 e documentos 79 somente quando a coluna Origem contem PGBL. Documentos 79 com qualquer outra origem sao descartados automaticamente antes da geracao dos arquivos.

Nao e necessario apagar manualmente arquivos ou pastas de DEVOLUCAO IS.

Um log em UTF-8 e salvo dentro da pasta MANHA da execucao.

GERAR EXECUTAVEL

Em uma maquina com Python instalado, execute gerar_executavel.bat. O arquivo sera criado em dist\AutomacaoRelatorios.exe.
