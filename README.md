# Cobrança de clientes com SAP, Excel e Outlook

Desenvolvi esta rotina para agilizar a preparação dos e-mails de cobrança. Extraimos o relatorio do SAP com os clientes com títulos vencidos em formato de Excel. O [script em Python](cobranca.py) usa essa planilha para preparar as mensagens no Outlook.

## Da exportação ao envio

1. O pandas lê a planilha, remove espaços dos cabeçalhos e converte os nomes das colunas para minúsculas.
2. A rotina mantém a primeira ocorrência de cada nome de cliente e ignora registros sem e-mail nessa seleção.
3. O Python preenche o destinatário, a cópia, o assunto com o nome do cliente e o texto em HTML solicitando a confirmação do pagamento ou o comprovante.
4. O Outlook abre cada mensagem com `Display()`. A pessoa responsável confere os dados e envia a cobrança.

## Como testar

Em um computador Windows com Outlook clássico configurado, crie um arquivo Excel com as colunas abaixo e salve como `clientes.xlsx`.

| names | email |
|---|---|
| Cliente Alfa | alfa@example.invalid |
| Cliente Alfa | alfa@example.invalid |
| Cliente Beta | beta@example.invalid |

```bash
python -m pip install -r requirements.txt
python cobranca.py
```

Informe o caminho da planilha quando solicitado. O exemplo deve abrir duas mensagens para revisão. Feche-as sem enviar.

A versão de portfólio omite a identidade visual, os dados de contato e a política interna de cobrança. O endereço em cópia é fictício.
