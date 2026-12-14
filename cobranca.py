import win32com.client as win32
import pandas as pd



# Solicitar caminho da planilha

caminho_planilha = input(
    "Digite o caminho completo da planilha: "
).strip('"')

# Ler planilha

df = pd.read_excel(caminho_planilha)

# Padronizar nomes das colunas
df.columns = df.columns.str.strip().str.lower()

# Remover duplicados por cliente

df = df.drop_duplicates(
    subset=["names"],
    keep="first"
)

# Outlook

outlook = win32.Dispatch("Outlook.Application")

# Loop dos emails

for i, row in df.iterrows():

    nome = str(row.get("names", "")).strip()
    destinatario = str(row.get("email", "")).strip()

    # Pular linhas sem email
    if destinatario in ["", "nan", "None"]:
        continue

    # HTML do email

    html = f"""
    <html>

    <body style="font-family:Calibri; font-size:11pt;">

    <p>Olá, tudo bem?</p>

    <p>
    Não identificamos o pagamento do título em aberto em nosso sistema:
    </p>

    <p>
    Por gentileza, vocês poderiam confirmar se houve o pagamento do mesmo?
    Se positivo, poderiam nos enviar o comprovante para darmos baixa no sistema?
    </p>

    <p>Obrigada pelo retorno.</p>
    <p>Equipe de Cobrança<br>Empresa Modelo</p>
    </body>
    </html>
    """

    # Criar email

    email = outlook.CreateItem(0)

    email.To = destinatario

    email.CC = "cobranca@example.invalid"

    email.Subject = f"TÍTULO VENCIDO - {nome}"

    email.HTMLBody = html

    # Abrir email
    email.Display()


print(
    "Todos os emails (1 por cliente) foram gerados e abertos no Outlook para revisão."
)
